"""Lightweight 100% offline ML block classifier for AISECT Learn structuring.

Combines TF-IDF n-grams on normalized text with 15 numeric layout/structural features
(font size ratio vs document median, bold/italic/centered flags, casing, length,
numbering depth, bullet/list cues) inside a scikit-learn Pipeline (`TfidfVectorizer` +
`StandardScaler` + `LogisticRegression`).

Bootstraps training data automatically from verified `output/*_structured.json` files
(aligning real raw StyleHints from `input/` when available) and saves the model to
`models/aisect_tagger.joblib`.

Retrain anytime:
    python -m src.offline_classifier --train
"""

from __future__ import annotations

import argparse
import json
import math
import re
import statistics
import tempfile
from collections import Counter
from pathlib import Path
from typing import Any, Optional

import joblib
import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import StratifiedKFold, cross_val_score
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler

from src.config import INPUT_DIR, OUTPUT_DIR, PROJECT_ROOT, strip_leading_numbering
from src.extractor import StyleHint

DEFAULT_MODEL_PATH = PROJECT_ROOT / "models" / "aisect_tagger.joblib"

NUMERIC_FEATURE_COLS = [
    "font_size_ratio",
    "is_bold",
    "is_italic",
    "is_centered",
    "is_list_item",
    "is_uppercase",
    "is_title_case",
    "char_length_log",
    "word_count_log",
    "numbering_depth",
    "starts_with_bullet",
    "starts_with_num_marker",
    "ends_with_colon",
    "ends_with_period",
    "ends_with_question",
]

_HIER_NUM_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)\.?\s+\S")
_BULLET_START_RE = re.compile(r"^\s*(?:[•●▪◦‣]|[-*+]\s+)")
_NUM_MARKER_RE = re.compile(r"^\s*(?:\d+[.)]|[a-zA-Z]\)|\(\d+\)|\([a-zA-Z]\))\s+")

_PRIOR_BY_LABEL: dict[str, tuple[float, bool, bool, bool]] = {
    # label -> (font_size_ratio, is_bold, is_italic, is_list_item)
    "h1": (1.42, True, False, False),
    "h2": (1.22, True, False, False),
    "h3": (1.10, True, False, False),
    "h4": (1.02, True, True, False),
    "body": (1.00, False, False, False),
    "bullet_list": (1.00, False, False, True),
    "numbered_list": (1.00, False, False, True),
    "learning_objectives": (1.00, False, False, True),
    "summary": (1.00, False, False, False),
    "review_questions": (1.00, False, False, True),
    "mcqs": (1.00, False, False, False),
}


def _numbering_depth(text: str) -> int:
    m = _HIER_NUM_RE.match(text)
    if not m:
        return 0
    parts = [p for p in m.group(1).split(".") if p]
    return min(len(parts), 5)


def _clean_text_for_tfidf(text: str) -> str:
    """Strip leading numbering/bullets so TF-IDF learns phrasing rather than section digits."""
    s = re.sub(r"^\s*[•●▪◦‣\-*]+\s*", "", text or "")
    _, body = strip_leading_numbering(s)
    return (body or s).strip()


def _is_title_case_ratio(text: str) -> float:
    words = [w for w in re.findall(r"[A-Za-z]+", text) if len(w) > 2]
    if not words:
        return 0.0
    cap = sum(1 for w in words if w[0].isupper())
    return 1.0 if (cap / len(words)) >= 0.70 else 0.0


def build_feature_row(
    text: str,
    style_hint: Optional[StyleHint] = None,
    median_body_pt: float = 12.0,
) -> dict[str, Any]:
    """Compute a single feature dictionary (text + 15 numeric layout features)."""
    clean = re.sub(r"\s+", " ", (text or "").strip())
    hint = style_hint or StyleHint()
    med = median_body_pt if median_body_pt and median_body_pt > 0 else 12.0
    sz_ratio = (hint.font_size_pt / med) if hint.font_size_pt else 1.0
    sz_ratio = max(0.6, min(sz_ratio, 3.0))

    alpha_chars = [c for c in clean if c.isalpha()]
    is_upper = 1.0 if (alpha_chars and sum(c.isupper() for c in alpha_chars) / len(alpha_chars) >= 0.85) else 0.0
    words = clean.split()

    return {
        "text": _clean_text_for_tfidf(clean),
        "font_size_ratio": float(sz_ratio),
        "is_bold": 1.0 if hint.is_bold else 0.0,
        "is_italic": 1.0 if hint.is_italic else 0.0,
        "is_centered": 1.0 if hint.alignment == "center" else 0.0,
        "is_list_item": 1.0 if hint.is_list_item else 0.0,
        "is_uppercase": is_upper,
        "is_title_case": _is_title_case_ratio(_clean_text_for_tfidf(clean)),
        "char_length_log": math.log1p(len(clean)),
        "word_count_log": math.log1p(len(words)),
        "numbering_depth": float(_numbering_depth(clean)),
        "starts_with_bullet": 1.0 if _BULLET_START_RE.match(clean) else 0.0,
        "starts_with_num_marker": 1.0 if _NUM_MARKER_RE.match(clean) else 0.0,
        "ends_with_colon": 1.0 if clean.endswith(":") else 0.0,
        "ends_with_period": 1.0 if clean.endswith(".") else 0.0,
        "ends_with_question": 1.0 if clean.endswith("?") else 0.0,
    }


def _norm_key(text: str) -> str:
    _, body = strip_leading_numbering(text or "")
    s = re.sub(r"[^a-z0-9]+", " ", (body or text or "").lower()).strip()
    return s[:100]


def _extract_raw_hint_lookup(
    source_filename: str,
    input_dir: Path,
) -> tuple[dict[str, StyleHint], float]:
    """If the original raw file exists in input/, align its real StyleHints by text key."""
    if not input_dir.exists() or not source_filename:
        return {}, 12.0

    # Match exact name or clean stem (e.g. .doc vs .docx)
    from src.legacy_converter import clean_stem, extract_any, sniff_format

    target_stem = clean_stem(source_filename).lower()
    match_path: Optional[Path] = None
    exact = input_dir / source_filename
    if exact.exists() and sniff_format(exact) != "unknown":
        match_path = exact
    else:
        for p in input_dir.iterdir():
            if p.is_file() and clean_stem(p.name).lower() == target_stem and sniff_format(p) != "unknown":
                match_path = p
                break

    if match_path is None:
        return {}, 12.0

    try:
        with tempfile.TemporaryDirectory(prefix="aisect_cls_") as tmp:
            raw_doc = extract_any(
                match_path,
                temp_images_dir=Path(tmp) / "imgs",
                converted_dir=Path(tmp) / "conv",
                clean_temp_images=False,
            )
    except Exception:
        return {}, 12.0

    sizes = [
        b.style_hint.font_size_pt
        for b in raw_doc.blocks
        if b.type == "paragraph" and b.style_hint.font_size_pt and len(b.text) > 40
    ]
    if not sizes:
        sizes = [
            b.style_hint.font_size_pt
            for b in raw_doc.blocks
            if b.type == "paragraph" and b.style_hint.font_size_pt
        ]
    median_pt = float(statistics.median(sizes)) if sizes else 12.0

    lookup: dict[str, StyleHint] = {}
    for b in raw_doc.blocks:
        if b.type == "paragraph" and b.text.strip():
            k = _norm_key(b.text)
            if k and k not in lookup:
                lookup[k] = b.style_hint
    return lookup, median_pt


def _prior_hint_for_label(label: str, median_pt: float) -> StyleHint:
    ratio, bold, italic, is_list = _PRIOR_BY_LABEL.get(label, (1.0, False, False, False))
    ltype = "numbered" if label == "numbered_list" else ("bullet" if is_list else None)
    return StyleHint(
        is_bold=bold,
        is_italic=italic,
        font_size_pt=round(median_pt * ratio, 1),
        is_list_item=is_list,
        list_type=ltype,
    )


def collect_training_samples(
    output_dir: Path = OUTPUT_DIR,
    input_dir: Path = INPUT_DIR,
) -> tuple[pd.DataFrame, list[str], dict[str, Any]]:
    """Bootstrap labeled block samples from verified `output/*_structured.json` files."""
    json_files = sorted(output_dir.glob("*_structured.json")) if output_dir.exists() else []
    rows: list[dict[str, Any]] = []
    labels: list[str] = []
    used_files: list[str] = []

    for jp in json_files:
        try:
            data = json.loads(jp.read_text(encoding="utf-8"))
        except Exception:
            continue

        chapters = data.get("chapters") or []
        if not chapters:
            continue

        source_name = data.get("source_filename") or ""
        hint_lookup, median_pt = _extract_raw_hint_lookup(source_name, input_dir)
        file_samples = 0

        for ch in chapters:
            blocks = ch.get("blocks") or []
            for blk in blocks:
                btype = blk.get("block_type")
                txt = (blk.get("text") or "").strip()
                if not txt or btype not in (
                    "h1", "h2", "h3", "h4", "body", "bullet_list", "numbered_list"
                ):
                    continue
                hint = hint_lookup.get(_norm_key(txt)) or _prior_hint_for_label(btype, median_pt)
                rows.append(build_feature_row(txt, hint, median_pt))
                labels.append(btype)
                file_samples += 1

                # Add unnumbered variant for headings so classifier handles unnumbered bold headings too
                if btype in ("h1", "h2", "h3") and _numbering_depth(txt) > 0:
                    _, core = strip_leading_numbering(txt)
                    if core and len(core) >= 3:
                        rows.append(build_feature_row(core, hint, median_pt))
                        labels.append(btype)
                        file_samples += 1

            # Pedagogical sections (skip chapters with legacy swallow-bug corruption)
            objs = ch.get("learning_objectives") or []
            if not ch.get("objectives_generated_by_ai") and 1 <= len(objs) <= 15:
                for obj in objs:
                    if isinstance(obj, str) and obj.strip():
                        rows.append(build_feature_row(obj, _prior_hint_for_label("learning_objectives", median_pt), median_pt))
                        labels.append("learning_objectives")
                        file_samples += 1

            sums = ch.get("summary_paragraphs") or []
            if not ch.get("summary_generated_by_ai") and 1 <= len(sums) <= 12:
                for sp in sums:
                    if isinstance(sp, str) and sp.strip():
                        rows.append(build_feature_row(sp, _prior_hint_for_label("summary", median_pt), median_pt))
                        labels.append("summary")
                        file_samples += 1

            revs = ch.get("review_questions") or []
            if not ch.get("questions_generated_by_ai") and 1 <= len(revs) <= 25:
                for rq in revs:
                    if isinstance(rq, str) and rq.strip():
                        rows.append(build_feature_row(rq, _prior_hint_for_label("review_questions", median_pt), median_pt))
                        labels.append("review_questions")
                        file_samples += 1

            mcqs = ch.get("mcqs") or []
            if not ch.get("questions_generated_by_ai") and 1 <= len(mcqs) <= 25:
                for m in mcqs:
                    q = (m.get("question") or "").strip() if isinstance(m, dict) else ""
                    if q and "specifically examined in section" not in q.lower():
                        rows.append(build_feature_row(q, _prior_hint_for_label("mcqs", median_pt), median_pt))
                        labels.append("mcqs")
                        file_samples += 1

        if file_samples > 0:
            used_files.append(jp.name)

    if not rows:
        return pd.DataFrame(), [], {"files": [], "counts": {}}

    df = pd.DataFrame(rows)
    # Drop ultra-rare classes with < 2 samples so stratified splitting & LR never fail
    counts = Counter(labels)
    keep_idx = [i for i, lbl in enumerate(labels) if counts[lbl] >= 2]
    df = df.iloc[keep_idx].reset_index(drop=True)
    labels = [labels[i] for i in keep_idx]

    meta = {
        "files": used_files,
        "counts": dict(Counter(labels)),
    }
    return df, labels, meta


def _build_sklearn_pipeline() -> Pipeline:
    pre = ColumnTransformer(
        transformers=[
            (
                "tfidf",
                TfidfVectorizer(
                    ngram_range=(1, 2),
                    max_features=5000,
                    sublinear_tf=True,
                    lowercase=True,
                    strip_accents="unicode",
                ),
                "text",
            ),
            ("layout", StandardScaler(), NUMERIC_FEATURE_COLS),
        ],
        remainder="drop",
    )
    clf = LogisticRegression(
        max_iter=1500,
        C=2.0,
        class_weight="balanced",
        random_state=42,
    )
    return Pipeline([("features", pre), ("clf", clf)])


def train_classifier(
    output_dir: Path = OUTPUT_DIR,
    input_dir: Path = INPUT_DIR,
    model_path: Path = DEFAULT_MODEL_PATH,
) -> dict[str, Any]:
    """Train the offline block classifier from verified JSONs and save to disk."""
    df, labels, meta = collect_training_samples(output_dir=output_dir, input_dir=input_dir)
    if df.empty or len(set(labels)) < 2:
        raise RuntimeError(
            f"Not enough labeled training samples in '{output_dir}' (*_structured.json). "
            "Process at least one book first."
        )

    pipe = _build_sklearn_pipeline()

    # Cross-validation score when every class has >= 3 samples
    min_cls = min(Counter(labels).values())
    cv_acc: Optional[float] = None
    if min_cls >= 3 and len(labels) >= 20:
        n_splits = min(5, min_cls)
        cv = StratifiedKFold(n_splits=n_splits, shuffle=True, random_state=42)
        scores = cross_val_score(pipe, df, labels, cv=cv, scoring="accuracy")
        cv_acc = round(float(scores.mean()), 4)

    pipe.fit(df, labels)
    train_acc = round(float(pipe.score(df, labels)), 4)

    model_path.parent.mkdir(parents=True, exist_ok=True)
    bundle = {
        "pipeline": pipe,
        "classes": list(pipe.classes_),
        "metadata": {
            "num_samples": len(labels),
            "files": meta["files"],
            "class_counts": meta["counts"],
            "cv_accuracy": cv_acc,
            "train_accuracy": train_acc,
        },
    }
    joblib.dump(bundle, model_path, compress=3)
    return bundle["metadata"] | {"model_path": str(model_path)}


# ---------------------------------------------------------------------------
# Runtime Inference Wrapper with Clean Fallback
# ---------------------------------------------------------------------------
class OfflineBlockClassifier:
    """Lazy-loading wrapper around `models/aisect_tagger.joblib`."""

    def __init__(self, model_path: Path = DEFAULT_MODEL_PATH) -> None:
        self.model_path = Path(model_path)
        self._pipeline: Optional[Pipeline] = None
        self._classes: list[str] = []
        self._load_attempted = False

    def _ensure_loaded(self) -> bool:
        if self._load_attempted:
            return self._pipeline is not None
        self._load_attempted = True
        if not self.model_path.exists():
            return False
        try:
            bundle = joblib.load(self.model_path)
            self._pipeline = bundle["pipeline"]
            self._classes = list(bundle.get("classes") or self._pipeline.classes_)
            return True
        except Exception:
            self._pipeline = None
            return False

    @property
    def is_ready(self) -> bool:
        return self._ensure_loaded()

    def predict_block(
        self,
        text: str,
        style_hint: Optional[StyleHint] = None,
        median_body_pt: float = 12.0,
    ) -> tuple[Optional[str], float]:
        """Predict (label, confidence) for one block, or (None, 0.0) if unavailable."""
        res = self.predict_blocks([(text, style_hint)], median_body_pt=median_body_pt)
        return res[0] if res else (None, 0.0)

    def predict_blocks(
        self,
        items: list[tuple[str, Optional[StyleHint]]],
        median_body_pt: float = 12.0,
    ) -> list[tuple[Optional[str], float]]:
        """Batch-predict (label, confidence) for a list of (text, StyleHint)."""
        if not items or not self._ensure_loaded() or self._pipeline is None:
            return [(None, 0.0) for _ in items]

        rows = [build_feature_row(txt, hint, median_body_pt) for txt, hint in items]
        df = pd.DataFrame(rows)
        try:
            probs = self._pipeline.predict_proba(df)
            classes = self._classes
            out: list[tuple[Optional[str], float]] = []
            for row_probs in probs:
                best_idx = int(row_probs.argmax())
                out.append((str(classes[best_idx]), float(row_probs[best_idx])))
            return out
        except Exception:
            return [(None, 0.0) for _ in items]


_CACHED_CLASSIFIER: Optional[OfflineBlockClassifier] = None


def get_offline_classifier(model_path: Path = DEFAULT_MODEL_PATH) -> OfflineBlockClassifier:
    """Return a cached OfflineBlockClassifier instance (auto-loading if trained)."""
    global _CACHED_CLASSIFIER
    if _CACHED_CLASSIFIER is None or _CACHED_CLASSIFIER.model_path != Path(model_path):
        _CACHED_CLASSIFIER = OfflineBlockClassifier(model_path)
    return _CACHED_CLASSIFIER


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Train or inspect the 100% offline AISECT Learn block classifier."
    )
    parser.add_argument(
        "--train",
        action="store_true",
        help="Bootstrap training data from output/*_structured.json and save models/aisect_tagger.joblib.",
    )
    parser.add_argument("--output-dir", type=str, default=str(OUTPUT_DIR))
    parser.add_argument("--input-dir", type=str, default=str(INPUT_DIR))
    parser.add_argument("--model-path", type=str, default=str(DEFAULT_MODEL_PATH))
    args = parser.parse_args(argv)

    if not args.train:
        parser.print_help()
        return 0

    stats = train_classifier(
        output_dir=Path(args.output_dir),
        input_dir=Path(args.input_dir),
        model_path=Path(args.model_path),
    )
    print(f"Trained AISECT offline tagger -> {stats['model_path']}")
    print(f"  Files used    : {len(stats['files'])} ({', '.join(stats['files'])})")
    print(f"  Total samples : {stats['num_samples']}")
    print(f"  Train accuracy: {stats['train_accuracy']:.2%}")
    if stats.get("cv_accuracy") is not None:
        print(f"  CV accuracy   : {stats['cv_accuracy']:.2%}")
    print(f"  Classes       : {stats['class_counts']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
