"""Input normalisation: detect real file type, convert legacy .doc -> .docx, list input files.

Handles three real-world cases:
  * normal `*.docx`
  * legacy `*.doc` (OLE2 binary Word) -> converted via MS Word COM (Windows) or LibreOffice
  * Word files whose name has NO usable extension, e.g. "4. Pedagogy in ECE Nursery Education (P-5)"
    (detected from the file's magic bytes, so `Path.suffix` quirks like ". Pedagogy in ECE..." never matter)
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Literal, Optional

FileKind = Literal["docx", "doc", "unknown"]

_OLE_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"


class LegacyConversionError(RuntimeError):
    """Raised when a legacy .doc cannot be converted to .docx."""


def sniff_format(path: str | Path) -> FileKind:
    """Identify a Word file from its content (not its extension)."""
    p = Path(path)
    try:
        with p.open("rb") as fh:
            head = fh.read(8)
    except OSError:
        return "unknown"
    if head.startswith(b"PK"):
        try:
            with zipfile.ZipFile(p) as zf:
                return "docx" if "word/document.xml" in zf.namelist() else "unknown"
        except zipfile.BadZipFile:
            return "unknown"
    if head == _OLE_MAGIC:
        return "doc"
    return "unknown"


def clean_stem(name: str | Path) -> str:
    """File stem safe for output names. Only strips a real .docx/.doc extension."""
    n = Path(str(name)).name
    low = n.lower()
    for ext in (".docx", ".doc"):
        if low.endswith(ext):
            n = n[: -len(ext)]
            break
    n = re.sub(r'[<>:"/\\|?*]', "_", n).strip().rstrip(".").strip()
    return n or "document"


def list_input_files(input_dir: str | Path) -> list[Path]:
    """All Word manuscripts in a folder, including extension-less ones. Skips Office lock files."""
    d = Path(input_dir)
    if not d.exists():
        return []
    out: list[Path] = []
    for p in sorted(d.iterdir()):
        if not p.is_file() or p.name.startswith(("~$", ".")):
            continue
        if p.suffix.lower() in (".docx", ".doc") or sniff_format(p) in ("docx", "doc"):
            out.append(p)
    return out


# ---------------------------------------------------------------------------
# Converters
# ---------------------------------------------------------------------------
def _convert_with_word_com(src: Path, dst: Path) -> None:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        document = word.Documents.Open(
            str(src.resolve()), ReadOnly=True, ConfirmConversions=False, AddToRecentFiles=False
        )
        try:
            document.SaveAs2(str(dst.resolve()), FileFormat=16)  # 16 = wdFormatXMLDocument (.docx)
        finally:
            document.Close(False)
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _find_soffice() -> Optional[str]:
    for exe in ("soffice", "libreoffice", "soffice.exe"):
        found = shutil.which(exe)
        if found:
            return found
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
    ]
    return next((c for c in candidates if Path(c).exists()), None)


def _convert_with_libreoffice(src: Path, dst: Path) -> None:
    soffice = _find_soffice()
    if not soffice:
        raise LegacyConversionError("LibreOffice (soffice) was not found.")
    out_dir = dst.parent
    with tempfile.TemporaryDirectory(prefix="lo_profile_") as profile:
        profile_uri = Path(profile).resolve().as_uri()
        cmd = [
            soffice,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--convert-to",
            "docx:MS Word 2007 XML",
            "--outdir",
            str(out_dir),
            str(src),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
    produced = out_dir / f"{src.stem}.docx"
    if proc.returncode != 0 or not produced.exists():
        raise LegacyConversionError(f"LibreOffice conversion failed: {proc.stderr.strip() or proc.stdout.strip()}")
    if produced.resolve() != dst.resolve():
        shutil.move(str(produced), str(dst))


def ensure_docx(path: str | Path, work_dir: str | Path) -> Path:
    """Return a real `.docx` path for any supported Word input (converting `.doc` if needed)."""
    src = Path(path)
    work = Path(work_dir)
    work.mkdir(parents=True, exist_ok=True)
    kind = sniff_format(src)

    if kind == "docx":
        if src.suffix.lower() == ".docx":
            return src
        dst = work / f"{clean_stem(src.name)}.docx"
        shutil.copy2(src, dst)
        return dst

    if kind == "doc":
        stem = clean_stem(src.name)
        staged = work / f"{stem}.doc"
        shutil.copy2(src, staged)  # converters need a real '.doc' extension
        dst = work / f"{stem}.docx"
        if dst.exists():
            dst.unlink()
        errors: list[str] = []
        if os.name == "nt":
            try:
                _convert_with_word_com(staged, dst)
                if dst.exists():
                    return dst
            except Exception as exc:  # pywin32 missing, Word not installed, etc.
                errors.append(f"MS Word COM: {exc}")
        try:
            _convert_with_libreoffice(staged, dst)
            if dst.exists():
                return dst
        except Exception as exc:
            errors.append(f"LibreOffice: {exc}")
        raise LegacyConversionError(
            f"Could not convert legacy .doc '{src.name}' to .docx. Install MS Word (+ `pip install pywin32`) "
            f"or LibreOffice, or re-save the file as .docx.  Details: " + " | ".join(errors)
        )

    raise LegacyConversionError(
        f"'{src.name}' does not look like a Word document (.docx / .doc). Please check the file."
    )
