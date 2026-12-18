"""AISECT Learn Flip-Book Studio — full-width reader workspace.

Layout
  Sidebar   : manuscript upload / batch select, AI & export settings, resume saved book
  Top bar   : Studio Action Bar (palette swatches + pickers, ✏️ Edit Page, quick downloads)
  Main      : Flip-Book Reader at 100% width (+ Quick-Edit, Outline tabs)
  Floating  : ✨ AISECT Copilot pill (bottom-right) -> popup chat that knows the page you are viewing

Speed model
  * Palette changes are previewed instantly in the browser (live recolor of the pages on screen).
    The real DOCX / PDF is only rebuilt when the user asks to download (render results are cached).
  * Extraction + Gemini structuring run once; every later edit re-runs layout only.
"""

from __future__ import annotations

import base64
import inspect
import os
import time
from pathlib import Path

import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from PIL import Image

from src.config import PROJECT_ROOT

# --- load GEMINI_API_KEY from <project>/.env before anything reads the environment -------------------
load_dotenv(PROJECT_ROOT / ".env")
load_dotenv()

from src import chat_agent  # noqa: E402  (must come after load_dotenv)
from src.ai_structurer import (  # noqa: E402
    ContentBlock,
    MissingApiKeyError,
    StructuredDocument,
    _apply_hierarchical_numbering,
    _get_api_key,
)
from src.config import (  # noqa: E402
    ASSETS_DIR,
    IMAGE_MIN_RES_WIDTH_PX,
    INPUT_DIR,
    LOGO_INDIA_PATH,
    LOGO_PATH,
    PROJECTS_DIR,
    UPLOADS_DIR,
)
from src.legacy_converter import list_input_files, sniff_format  # noqa: E402
from src.page_mapper import build_page_map  # noqa: E402
from src.pipeline import (  # noqa: E402
    build_docx_only,
    list_cached_projects,
    load_structured,
    rebuild_outputs,
    run_full_pipeline,
    save_structured,
)
from src.theme import DEFAULT_THEME, PRESETS, Theme, make_theme  # noqa: E402
from src.viewer import build_viewer_html, render_viewer  # noqa: E402

st.set_page_config(
    page_title="AISECT Learn Flip-Book Studio",
    page_icon="📘",
    layout="wide",
    initial_sidebar_state="expanded",
)

ss = st.session_state

ENGINE_AI = "Gemini AI"
ENGINE_OFFLINE = "Offline rule-based (no API key)"
COVER_LABELS = {
    "classic": "Classic — AISECT curved hero",
    "premium": "Premium — dark executive gradient",
    "modern": "Modern — clean canvas, bold colour block",
}
TEXT_TYPES = ["h1", "h2", "h3", "h4", "body", "bullet_list", "numbered_list"]
INSERT_TYPES = ["body", "h1", "h2", "h3", "bullet_list", "numbered_list", "callout"]
CHAT_EXAMPLES = [
    "Enhance front cover design",
    "Add a diagram box on Chapter 1 opening page",
    "Shorten summary on current page",
]
VIEWER_HEIGHT = 820

_DEFAULTS = {
    "structured": None,
    "stem": "",
    "docx_path": None,
    "pdf_path": None,
    "engine": "",
    "page_map": None,
    "primary_color": "#" + DEFAULT_THEME.primary,
    "secondary_color": "#" + DEFAULT_THEME.secondary,
    "preset_choice": DEFAULT_THEME.name,
    "docx_theme": (DEFAULT_THEME.primary, DEFAULT_THEME.secondary),   # palette the DOCX file was built with
    "pdf_theme": (DEFAULT_THEME.primary, DEFAULT_THEME.secondary),    # palette the PDF file was rendered with
    "chat": [],
    "history": [],
    "current_page": 1,
    "goto_page": 0,
    "goto_nonce": 0,
    "view_mode": "reader",
    "edit_open": False,
    "dirty": False,
    "qe_ver": 0,
    "batch_results": [],
    "pending_palette": None,
    "pending_qe_block": None,
    "pending_action": None,
    "export_pdf": True,
    "last_render_s": None,
    "engine_choice": ENGINE_AI if _get_api_key() else ENGINE_OFFLINE,  # never offline when .env has a key
}
for _k, _v in _DEFAULTS.items():
    ss.setdefault(_k, _v)


def _stretch(fn) -> dict:
    """Full-width kwargs working on both old (use_container_width) and new (width='stretch') Streamlit."""
    return {"width": "stretch"} if "width" in inspect.signature(fn).parameters else {"use_container_width": True}


# ---------------------------------------------------------------------------
# Styling
# ---------------------------------------------------------------------------
_STATIC_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Plus+Jakarta+Sans:wght@600;700;800&display=swap');

:root {
    --aisect-bg: #F3F6FB;
    --aisect-card: #FFFFFF;
    --aisect-dark: #0F172A;
    --aisect-dark-2: #1E293B;
    --aisect-orange: #E36C0A;
    --aisect-orange-bright: #F97316;
    --aisect-orange-hover: #C85D06;
    --aisect-blue: #124395;
    --aisect-ink: #0F172A;
    --aisect-muted: #475569;
    --aisect-border: #E2E8F0;
    --aisect-shadow: 0 4px 18px rgba(15, 23, 42, 0.06);
}

/* ---- Light Main Workspace + Typography ---- */
.stApp, [data-testid="stAppViewContainer"] {
    background:
        radial-gradient(circle at 14% 6%, rgba(227, 108, 10, 0.06) 0%, transparent 40%),
        radial-gradient(circle at 88% 10%, rgba(18, 67, 149, 0.07) 0%, transparent 44%),
        linear-gradient(180deg, #F3F6FC 0%, #F8FAFC 62%, #FDF7F2 100%) !important;
    color: var(--aisect-ink) !important;
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
}
[data-testid="stIconMaterial"], .material-symbols-rounded, .material-icons {
    font-family: 'Material Symbols Rounded', 'Material Icons' !important;
}
.stMarkdown, .stMarkdown p, .stMarkdown li, label, .stCaption,
input, textarea, select, [data-baseweb="select"], [data-baseweb="input"] {
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
}
h1, h2, h3, h4, .studio-hero-title, .section-badge, .sidebar-card-title,
.stat-label, .stat-value, .kpi-title, .kpi-sub {
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important;
}

/* ---- Hide Streamlit Default Clutter & Keep Sidebar Expand Toggle Visible ---- */
#MainMenu, footer, [data-testid="stDecoration"], [data-testid="stMainMenu"],
[data-testid="stToolbarActions"], [data-testid="stAppDeployButton"],
[data-testid="stStatusWidget"], .stAppDeployButton {
    display: none !important;
    visibility: hidden !important;
}
header[data-testid="stHeader"] {
    background: transparent !important;
    height: auto !important;
    min-height: 2.2rem !important;
    pointer-events: none !important;
}
[data-testid="stToolbar"] {
    background: transparent !important;
    pointer-events: none !important;
}
[data-testid="stExpandSidebarButton"] {
    pointer-events: auto !important;
    background: #124395 !important;
    border: 1.5px solid #E36C0A !important;
    border-radius: 10px !important;
    box-shadow: 0 4px 12px rgba(18, 67, 149, 0.28) !important;
    color: #FFFFFF !important;
    margin: 0.25rem 0 0 0.35rem !important;
}
[data-testid="stExpandSidebarButton"] svg {
    fill: #FFFFFF !important;
    color: #FFFFFF !important;
}
[data-testid="stExpandSidebarButton"]:hover {
    background: #E36C0A !important;
    border-color: #C85D06 !important;
}
.block-container {
    padding: 2.05rem 1.5rem 4.75rem 1.5rem !important;
    max-width: 100% !important;
}

/* ---- Executive Dual-Brand Hero Section (#E36C0A Orange + #124395 Royal Blue) ---- */
.studio-hero {
    position: relative;
    overflow: hidden;
    background-color: #E36C0A;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 1200 140' preserveAspectRatio='none'%3E%3Cdefs%3E%3ClinearGradient id='og' x1='0%25' y1='0%25' x2='100%25' y2='100%25'%3E%3Cstop offset='0%25' stop-color='%23D66206'/%3E%3Cstop offset='60%25' stop-color='%23E36C0A'/%3E%3Cstop offset='100%25' stop-color='%23EE7A1A'/%3E%3C/linearGradient%3E%3C/defs%3E%3Crect width='1200' height='140' fill='url(%23og)'/%3E%3Cpath d='M780,0 C860,48 845,98 755,140 L1200,140 L1200,0 Z' fill='%23124395'/%3E%3Cpath d='M755,0 C835,48 820,98 730,140 L759,140 C849,98 864,48 784,0 Z' fill='%23FFFFFF' fill-opacity='0.28'/%3E%3C/svg%3E");
    background-size: 100% 100%;
    border: 1px solid rgba(18, 67, 149, 0.25);
    border-top: 3px solid #E36C0A;
    border-radius: 16px;
    box-shadow: 0 10px 26px rgba(18, 67, 149, 0.16), 0 3px 10px rgba(227, 108, 10, 0.18);
    padding: 0.88rem 1.35rem 1.02rem 1.35rem;
    margin-bottom: 0.72rem;
}
.studio-hero::after {
    content: "";
    position: absolute;
    left: 0;
    right: 0;
    bottom: 0;
    height: 4px;
    background: linear-gradient(90deg, #124395 0%, #124395 55%, #E36C0A 100%);
}
.studio-hero-inner {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 1.15rem;
    flex-wrap: wrap;
}
.studio-hero-left {
    display: flex;
    align-items: center;
    gap: 1.0rem;
    flex: 1 1 480px;
    min-width: 0;
}
.studio-hero-logo-wrap {
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    background: rgba(255, 255, 255, 0.97);
    border: 1px solid rgba(255, 255, 255, 0.78);
    border-radius: 11px;
    padding: 0.28rem 0.62rem;
    box-shadow: 0 4px 12px rgba(18, 67, 149, 0.18);
}
.studio-hero-logo {
    max-height: 40px;
    max-width: 175px;
    width: auto;
    height: auto;
    object-fit: contain;
    display: block;
}
.studio-hero-divider {
    width: 2px;
    height: 38px;
    border-radius: 2px;
    background: linear-gradient(180deg, rgba(255, 255, 255, 0.85) 0%, rgba(255, 255, 255, 0.25) 100%);
    flex-shrink: 0;
}
.studio-hero-text {
    min-width: 0;
}
.studio-hero-title-row {
    display: flex;
    align-items: center;
    gap: 0.65rem;
    flex-wrap: wrap;
}
.studio-hero-title {
    margin: 0 !important;
    padding: 0 !important;
    color: #FFFFFF !important;
    font-size: 1.42rem !important;
    font-weight: 800 !important;
    line-height: 1.2 !important;
    letter-spacing: -0.02em;
    text-shadow: 0 1px 2px rgba(0, 0, 0, 0.16);
}
.hero-brand-blue {
    color: #FFFFFF !important;
}
.hero-brand-orange {
    color: #FFF3E0 !important;
}
.studio-hero-subtitle {
    margin: 0.25rem 0 0 0 !important;
    color: #FFF7ED !important;
    font-size: 0.85rem !important;
    font-weight: 500;
    line-height: 1.38;
    opacity: 0.96;
}
.studio-hero-pills {
    display: inline-flex;
    align-items: center;
    gap: 0.42rem;
    flex-wrap: wrap;
}
.hero-pill {
    display: inline-flex;
    align-items: center;
    gap: 0.28rem;
    padding: 0.18rem 0.62rem;
    border-radius: 999px;
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
    font-size: 0.7rem;
    font-weight: 700;
    letter-spacing: 0.01em;
    line-height: 1.3;
    white-space: nowrap;
}
.hero-pill-orange {
    background: rgba(255, 255, 255, 0.22);
    color: #FFFFFF;
    border: 1px solid rgba(255, 255, 255, 0.44);
}
.hero-pill-blue {
    background: #124395;
    color: #FFFFFF;
    border: 1px solid rgba(191, 219, 254, 0.55);
}
.hero-pill-slate {
    background: #FFFFFF;
    color: #124395;
    border: 1px solid #BFDBFE;
}
.studio-logo-fallback {
    font-family: 'Plus Jakarta Sans', sans-serif;
    font-weight: 800;
    font-size: 0.92rem;
    color: #124395;
    letter-spacing: 0.04em;
    white-space: nowrap;
}

/* ---- AISECT Royal Blue Executive Sidebar (#124395 + #E36C0A Highlights) ---- */
section[data-testid="stSidebar"] {
    background:
        radial-gradient(circle at 18% 0%, rgba(227, 108, 10, 0.22) 0%, transparent 32%),
        linear-gradient(180deg, #124395 0%, #0E377D 58%, #0A285E 100%) !important;
    border-right: 1px solid rgba(255, 255, 255, 0.14) !important;
    color: #F8FAFC !important;
}
section[data-testid="stSidebar"] > div:first-child {
    padding-top: 0.9rem !important;
}
section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] button {
    color: #FFFFFF !important;
    background: rgba(255, 255, 255, 0.14) !important;
    border: 1px solid rgba(255, 255, 255, 0.24) !important;
    border-radius: 8px !important;
}
section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] svg {
    fill: #FFFFFF !important;
    color: #FFFFFF !important;
}
section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] button:hover {
    background: #E36C0A !important;
    border-color: #FFFFFF !important;
}
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] label p,
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p {
    color: #F8FAFC !important;
    font-weight: 600 !important;
}
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {
    color: #BFDBFE !important;
}
section[data-testid="stSidebar"] [data-testid="stTooltipHoverTarget"] svg {
    stroke: #DBEAFE !important;
    color: #DBEAFE !important;
}
.sidebar-card-hdr {
    background: linear-gradient(135deg, #FFFFFF 0%, #F8FAFC 100%);
    border: 1px solid rgba(255, 255, 255, 0.9);
    border-left: 5px solid #E36C0A;
    border-radius: 13px;
    padding: 0.72rem 0.9rem;
    margin-bottom: 0.65rem;
    box-shadow: 0 6px 18px rgba(10, 40, 94, 0.30);
}
.sidebar-card-top {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 0.5rem;
}
.sidebar-card-title {
    color: #124395;
    font-size: 0.92rem;
    font-weight: 800;
    letter-spacing: -0.01em;
}
.sidebar-card-sub {
    color: #475569;
    font-size: 0.75rem;
    margin-top: 0.2rem;
    line-height: 1.32;
}
.status-pill {
    display: inline-flex;
    align-items: center;
    gap: 0.25rem;
    padding: 0.15rem 0.56rem;
    border-radius: 999px;
    font-size: 0.68rem;
    font-weight: 700;
    white-space: nowrap;
}
.status-pill-ready {
    background: #ECFDF5;
    color: #047857;
    border: 1px solid #A7F3D0;
}
.status-pill-warn {
    background: #FFF7ED;
    color: #C2410C;
    border: 1px solid #FED7AA;
}
.status-pill-info {
    background: #E36C0A;
    color: #FFFFFF;
    border: 1px solid #C85D06;
}
section[data-testid="stSidebar"] div[data-testid="stFileUploader"] {
    background: rgba(8, 25, 66, 0.32);
    border: 1px solid rgba(255, 255, 255, 0.18);
    border-radius: 13px;
    padding: 0.68rem 0.78rem;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {
    background: #FFFFFF !important;
    border: 1.5px dashed #E36C0A !important;
    border-radius: 10px !important;
    color: #0F172A !important;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] small,
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] span,
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] div {
    color: #475569 !important;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button {
    background: #E36C0A !important;
    color: #FFFFFF !important;
    border: 1px solid #C85D06 !important;
    border-radius: 8px !important;
    font-weight: 700 !important;
    box-shadow: 0 2px 6px rgba(227, 108, 10, 0.28) !important;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button * {
    color: #FFFFFF !important;
    fill: #FFFFFF !important;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover {
    background: #124395 !important;
    border-color: #124395 !important;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderFileName"] {
    color: #FFFFFF !important;
}
section[data-testid="stSidebar"] div[data-testid="stMultiSelect"] {
    background: rgba(8, 25, 66, 0.32);
    border: 1px solid rgba(255, 255, 255, 0.18);
    border-radius: 13px;
    padding: 0.62rem 0.78rem 0.72rem 0.78rem;
}
section[data-testid="stSidebar"] div[data-baseweb="input"] > div,
section[data-testid="stSidebar"] div[data-baseweb="select"] > div {
    background: #FFFFFF !important;
    border: 1px solid #BFDBFE !important;
    border-radius: 9px !important;
    color: #0F172A !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] span,
section[data-testid="stSidebar"] div[data-baseweb="select"] input,
section[data-testid="stSidebar"] div[data-baseweb="input"] input {
    color: #0F172A !important;
    -webkit-text-fill-color: #0F172A !important;
}
section[data-testid="stSidebar"] div[data-baseweb="select"] svg {
    fill: #475569 !important;
}
section[data-testid="stSidebar"] span[data-baseweb="tag"] {
    background: #E36C0A !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
}
section[data-testid="stSidebar"] details,
section[data-testid="stSidebar"] [data-testid="stExpander"] {
    background: rgba(8, 25, 66, 0.32) !important;
    border: 1px solid rgba(255, 255, 255, 0.18) !important;
    border-radius: 13px !important;
    overflow: hidden;
}
section[data-testid="stSidebar"] [data-testid="stExpander"] summary,
section[data-testid="stSidebar"] [data-testid="stExpander"] details > summary,
section[data-testid="stSidebar"] [data-testid="stExpander"] details[open] > summary,
section[data-testid="stSidebar"] [data-testid="stExpander"] summary:focus {
    background: rgba(8, 25, 66, 0.42) !important;
    color: #FFFFFF !important;
}
section[data-testid="stSidebar"] [data-testid="stExpander"] summary:hover {
    background: rgba(227, 108, 10, 0.25) !important;
    color: #FFFFFF !important;
}
section[data-testid="stSidebar"] [data-testid="stExpander"] summary *,
section[data-testid="stSidebar"] [data-testid="stExpander"] details[open] > summary * {
    color: #FFFFFF !important;
}
section[data-testid="stSidebar"] [data-testid="stExpander"] summary p {
    font-weight: 600 !important;
}
section[data-testid="stSidebar"] [data-testid="stExpander"] summary svg,
section[data-testid="stSidebar"] [data-testid="stExpander"] details[open] > summary svg {
    fill: #FDBA74 !important;
}
section[data-testid="stSidebar"] div[role="radiogroup"] p,
section[data-testid="stSidebar"] div[data-testid="stCheckbox"] p {
    color: #F8FAFC !important;
}
section[data-testid="stSidebar"] div.stButton > button[kind="secondary"] {
    background: rgba(255, 255, 255, 0.14) !important;
    color: #FFFFFF !important;
    border: 1px solid rgba(255, 255, 255, 0.34) !important;
}
section[data-testid="stSidebar"] div.stButton > button[kind="secondary"]:hover:not(:disabled) {
    background: #E36C0A !important;
    border-color: #E36C0A !important;
    color: #FFFFFF !important;
}
section[data-testid="stSidebar"] div.stButton > button[kind="primary"] {
    background: linear-gradient(135deg, #E36C0A 0%, #F07B1A 100%) !important;
    color: #FFFFFF !important;
    border: 1px solid #FDBA74 !important;
    font-weight: 800 !important;
    box-shadow: 0 6px 16px rgba(227, 108, 10, 0.36) !important;
}
section[data-testid="stSidebar"] div.stButton > button[kind="primary"]:disabled {
    background: rgba(255, 255, 255, 0.14) !important;
    border-color: rgba(255, 255, 255, 0.20) !important;
    color: #DBEAFE !important;
    box-shadow: none !important;
}
.sidebar-tip-box {
    background: rgba(8, 25, 66, 0.34);
    border: 1px solid rgba(255, 255, 255, 0.18);
    border-left: 4px solid #E36C0A;
    border-radius: 11px;
    padding: 0.6rem 0.78rem;
    margin-top: 0.5rem;
    color: #DBEAFE;
    font-size: 0.75rem;
    line-height: 1.42;
}
.sidebar-tip-box b {
    color: #FDBA74;
}

/* ---- Buttons & Clear Visual Hierarchy ---- */
div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button {
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important;
    font-weight: 600 !important;
    border-radius: 10px !important;
    min-height: 2.45rem;
    transition: all 0.16s ease !important;
}
.stApp div.stButton > button[kind="primary"],
.stApp div.stFormSubmitButton > button[kind="primary"] {
    background: linear-gradient(135deg, #E36C0A 0%, #EA580C 100%) !important;
    color: #FFFFFF !important;
    border: 1px solid #C85D06 !important;
    box-shadow: 0 4px 12px rgba(227, 108, 10, 0.28) !important;
}
.stApp div.stButton > button[kind="primary"]:hover:not(:disabled),
.stApp div.stFormSubmitButton > button[kind="primary"]:hover:not(:disabled) {
    background: linear-gradient(135deg, #C85D06 0%, #D94E04 100%) !important;
    border-color: #B45104 !important;
    transform: translateY(-1px);
    box-shadow: 0 6px 16px rgba(227, 108, 10, 0.34) !important;
}
.stApp div.stButton > button[kind="primary"]:disabled {
    background: #CBD5E1 !important;
    border-color: #CBD5E1 !important;
    color: #64748B !important;
    box-shadow: none !important;
}

/* Secondary Outlined Buttons (Edit Page, Download DOCX, Undo, Utilities) */
.stApp div.stButton > button[kind="secondary"],
.stApp div.stDownloadButton > button[kind="secondary"],
.stApp div[class*="st-key-dl_docx_"] button,
.stApp div[class*="st-key-sync_docx_"] button {
    background: #FFFFFF !important;
    color: #0F172A !important;
    border: 1.5px solid #CBD5E1 !important;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05) !important;
}
.stApp div.stButton > button[kind="secondary"]:hover:not(:disabled),
.stApp div.stDownloadButton > button[kind="secondary"]:hover:not(:disabled),
.stApp div[class*="st-key-dl_docx_"] button:hover:not(:disabled),
.stApp div[class*="st-key-sync_docx_"] button:hover:not(:disabled) {
    background: #FFF7ED !important;
    color: #C85D06 !important;
    border-color: #E36C0A !important;
    transform: translateY(-1px);
    box-shadow: 0 4px 10px rgba(227, 108, 10, 0.14) !important;
}

/* PDF Download / Sync CTA in Deep Executive Navy + Royal Blue */
.stApp div[class*="st-key-dl_pdf_"] button,
.stApp div[class*="st-key-sync_pdf_"] button,
.stApp div.stDownloadButton > button[kind="primary"] {
    background: linear-gradient(135deg, #124395 0%, #0F2D6B 100%) !important;
    color: #FFFFFF !important;
    border: 1px solid #0E2B63 !important;
    box-shadow: 0 3px 10px rgba(18, 67, 149, 0.25) !important;
}
.stApp div[class*="st-key-dl_pdf_"] button:hover:not(:disabled),
.stApp div[class*="st-key-sync_pdf_"] button:hover:not(:disabled),
.stApp div.stDownloadButton > button[kind="primary"]:hover:not(:disabled) {
    background: linear-gradient(135deg, #0D357A 0%, #092152 100%) !important;
    border-color: #081C47 !important;
    transform: translateY(-1px);
    box-shadow: 0 6px 14px rgba(18, 67, 149, 0.32) !important;
}
.stApp div[class*="st-key-sync_pdf_"] button:disabled {
    background: #CBD5E1 !important;
    border-color: #CBD5E1 !important;
    color: #64748B !important;
    box-shadow: none !important;
}

/* ---- Segmented Pill Tabs & Section Badges ---- */
.section-badge {
    display: inline-block;
    background: #FFF7ED;
    color: #C85D06;
    border-left: 4px solid #E36C0A;
    padding: 0.34rem 0.82rem;
    font-weight: 700;
    border-radius: 6px;
    margin: 0.2rem 0 0.65rem 0;
    font-size: 0.86rem;
}
.stTabs [data-baseweb="tab-list"] {
    gap: 6px;
    background: #FFFFFF;
    padding: 0.32rem 0.42rem;
    border-radius: 13px;
    border: 1px solid #E2E8F0;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
    margin-bottom: 0.15rem;
}
.stTabs [data-baseweb="tab"] {
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important;
    font-weight: 600 !important;
    color: #475569 !important;
    padding: 0.44rem 0.95rem !important;
    border-radius: 9px !important;
    border: none !important;
    transition: all 0.15s ease;
}
.stTabs [data-baseweb="tab"]:hover {
    color: #0F172A !important;
    background: #F1F5F9;
}
.stTabs [aria-selected="true"] {
    background: linear-gradient(135deg, #E36C0A 0%, #EA580C 100%) !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
    box-shadow: 0 3px 10px rgba(227, 108, 10, 0.28);
}
.stTabs [data-baseweb="tab-highlight"],
.stTabs [data-baseweb="tab-border"] {
    display: none !important;
}

/* ---- Studio Action Bar ---- */
.st-key-studio_bar {
    background: #FFFFFF !important;
    border: 1px solid #E2E8F0 !important;
    border-top: 3px solid #E36C0A !important;
    border-radius: 13px !important;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.05) !important;
    padding: 0.48rem 0.9rem !important;
    margin-bottom: 0.62rem !important;
}
.st-key-studio_bar div[data-testid="stColorPicker"] label { display: none; }
.st-key-studio_bar div[data-testid="stColorPicker"] > div { min-width: 0; }
.st-key-studio_bar button { white-space: nowrap !important; padding-left: 0.55rem !important; padding-right: 0.55rem !important; }
.bar-status {
    font-size: 0.79rem;
    color: #475569;
    line-height: 1.32;
    padding: 0.15rem 0.35rem;
}
.bar-status-top {
    display: flex;
    align-items: center;
    gap: 0.45rem;
    flex-wrap: wrap;
}
.bar-preset-name {
    color: #0F172A;
    font-family: 'Plus Jakarta Sans', sans-serif;
    font-weight: 700;
    font-size: 0.82rem;
}
.bar-page-chip {
    background: #FFF7ED;
    color: #C2410C;
    border: 1px solid #FED7AA;
    border-radius: 999px;
    padding: 0.06rem 0.5rem;
    font-size: 0.71rem;
    font-weight: 700;
}
.bar-state-sub {
    color: #475569;
    font-size: 0.74rem;
    margin-top: 0.1rem;
}

/* ---- Reader Frame, Top-Accented KPI Cards & Welcome View ---- */
.st-key-reader_wrap {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-top: 3px solid #124395;
    border-radius: 14px;
    box-shadow: 0 6px 20px rgba(15, 23, 42, 0.06);
    padding: 0.35rem;
    margin-bottom: 4.25rem;
    overflow: hidden;
}
.st-key-reader_wrap iframe,
.st-key-reader_wrap div[data-testid="stCustomComponentV1"],
.st-key-reader_wrap div[data-testid="stIFrame"] {
    height: clamp(420px, calc(100vh - 435px), 780px) !important;
    min-height: 420px !important;
    display: block !important;
}
.stat-card {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-top: 4px solid #E36C0A;
    border-radius: 14px;
    padding: 0.92rem 1.08rem;
    margin-bottom: 0.8rem;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.05);
}
div[data-testid="stColumn"]:nth-child(2) .stat-card,
div[data-testid="column"]:nth-child(2) .stat-card { border-top-color: #124395; }
div[data-testid="stColumn"]:nth-child(3) .stat-card,
div[data-testid="column"]:nth-child(3) .stat-card { border-top-color: #E36C0A; }
div[data-testid="stColumn"]:nth-child(4) .stat-card,
div[data-testid="column"]:nth-child(4) .stat-card { border-top-color: #124395; }
.stat-label {
    color: #475569;
    font-size: 0.72rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.05em;
}
.stat-value {
    color: #0F172A;
    font-size: 1.32rem;
    font-weight: 800;
    margin-top: 0.22rem;
}

/* Welcome Executive KPI Grid + Quick-Start Banner */
.welcome-grid {
    display: grid;
    grid-template-columns: repeat(4, minmax(0, 1fr));
    gap: 0.9rem;
    margin: 0.4rem 0 1.0rem 0;
}
@media (max-width: 1100px) {
    .welcome-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
}
.kpi-card {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 14px;
    padding: 0.95rem 1.05rem;
    box-shadow: 0 4px 16px rgba(15, 23, 42, 0.05);
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    gap: 0.55rem;
}
.kpi-orange { border-top: 4px solid #E36C0A; }
.kpi-blue { border-top: 4px solid #124395; }
.kpi-emerald { border-top: 4px solid #059669; }
.kpi-amber { border-top: 4px solid #D97706; }
.kpi-top {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 0.5rem;
}
.kpi-tag {
    font-size: 0.69rem;
    font-weight: 700;
    letter-spacing: 0.05em;
    text-transform: uppercase;
    color: #64748B;
}
.kpi-icon {
    width: 30px;
    height: 30px;
    border-radius: 9px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    font-size: 0.92rem;
    font-weight: 700;
}
.kpi-icon-orange { background: #FFF7ED; color: #C2410C; border: 1px solid #FED7AA; }
.kpi-icon-blue { background: #EFF6FF; color: #124395; border: 1px solid #BFDBFE; }
.kpi-icon-emerald { background: #ECFDF5; color: #047857; border: 1px solid #A7F3D0; }
.kpi-icon-amber { background: #FFFBEB; color: #B45309; border: 1px solid #FDE68A; }
.kpi-title {
    color: #0F172A;
    font-size: 1.05rem;
    font-weight: 800;
    line-height: 1.22;
}
.kpi-sub {
    color: #475569;
    font-size: 0.78rem;
    font-weight: 500;
    line-height: 1.38;
}
.kpi-bar {
    height: 4px;
    border-radius: 999px;
    background: #F1F5F9;
    overflow: hidden;
}
.kpi-bar > span {
    display: block;
    height: 100%;
    border-radius: 999px;
}
.kpi-orange .kpi-bar > span { width: 82%; background: #E36C0A; }
.kpi-blue .kpi-bar > span { width: 92%; background: #124395; }
.kpi-emerald .kpi-bar > span { width: 88%; background: #059669; }
.kpi-amber .kpi-bar > span { width: 100%; background: #D97706; }

.empty-state {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-left: 5px solid #E36C0A;
    border-radius: 14px;
    box-shadow: 0 4px 16px rgba(15, 23, 42, 0.05);
    padding: 1.65rem 1.85rem;
    text-align: center;
    color: #475569;
    margin: 0.2rem 0;
}
.empty-state h3 {
    color: #0F172A !important;
    font-size: 1.24rem !important;
    font-weight: 800 !important;
    margin-bottom: 0.4rem !important;
}
.empty-state p {
    color: #475569;
    font-size: 0.92rem;
    line-height: 1.55;
    margin-bottom: 1.05rem;
}
.empty-steps {
    display: flex;
    justify-content: center;
    gap: 0.7rem;
    flex-wrap: wrap;
}
.empty-step {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 999px;
    padding: 0.36rem 0.88rem;
    font-size: 0.8rem;
    font-weight: 600;
    color: #0F172A;
}
.empty-step b {
    color: #E36C0A;
}
.dirty-flag {
    color: #C85D06;
    font-weight: 700;
}

/* ---- Floating AISECT Copilot (vibrant orange-to-blue gradient pill) ---- */
.st-key-copilot_float {
    position: fixed !important;
    bottom: 14px;
    right: 24px;
    z-index: 9999;
    width: auto !important;
}
.st-key-copilot_float button {
    background: linear-gradient(120deg, #E36C0A 0%, #E36C0A 44%, #124395 58%, #124395 100%) !important;
    color: #FFFFFF !important;
    border: 1px solid rgba(255, 255, 255, 0.38) !important;
    border-radius: 999px !important;
    padding: 0.62rem 1.32rem !important;
    font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important;
    font-weight: 700 !important;
    font-size: 0.94rem !important;
    letter-spacing: 0.01em;
    box-shadow: 0 8px 24px rgba(18, 67, 149, 0.30), 0 3px 10px rgba(227, 108, 10, 0.28) !important;
    transition: all 0.16s ease !important;
}
.st-key-copilot_float button p,
.st-key-copilot_float button span,
.st-key-copilot_float button svg {
    color: #FFFFFF !important;
    fill: #FFFFFF !important;
}
.st-key-copilot_float button:hover {
    filter: brightness(1.08);
    transform: translateY(-2px);
    box-shadow: 0 12px 30px rgba(15, 23, 42, 0.42), 0 4px 12px rgba(227, 108, 10, 0.36) !important;
}
div[data-testid="stPopoverBody"] {
    width: 390px !important;
    max-width: 94vw !important;
    max-height: 78vh;
    overflow-y: auto;
    background: #FFFFFF !important;
    border-radius: 14px !important;
    border: 1px solid #E2E8F0 !important;
    border-top: 4px solid #E36C0A !important;
    box-shadow: 0 16px 38px rgba(15, 23, 42, 0.20) !important;
}

/* ---- Inline Edit-Page drawer (docked to the right of the reader) ---- */
.st-key-edit_drawer {
    position: fixed !important;
    top: 7.4rem;
    right: 1.1rem;
    width: 410px;
    max-width: 40vw;
    max-height: calc(100vh - 9.4rem);
    overflow-y: auto;
    background: #FFFFFF !important;
    border: 1px solid #E2E8F0 !important;
    border-left: 5px solid #E36C0A !important;
    border-radius: 14px !important;
    box-shadow: 0 12px 34px rgba(15, 23, 42, 0.16) !important;
    padding: 0.9rem 1.05rem;
    z-index: 900;
}
</style>
"""


def _dynamic_css() -> str:
    """Per-run CSS: circular two-tone swatch buttons (real Streamlit buttons) + reader margin when the drawer is open."""
    rules = []
    for i, (name, (p, s)) in enumerate(PRESETS.items()):
        ring = "0 0 0 3px #124395" if ss.preset_choice == name else "0 0 0 1.5px #CBD5E1"
        rules.append(
            f".stApp .st-key-sw_{i} {{ width:38px !important; }}"
            f".stApp .st-key-sw_{i} button {{ background:linear-gradient(135deg,#{p} 50%,#{s} 50%) !important; border-radius:50% !important;"
            f" width:32px !important; min-width:32px !important; height:32px !important; min-height:32px !important; padding:0 !important;"
            f" border:2px solid #fff !important; box-shadow:{ring} !important; }}"
            f".stApp .st-key-sw_{i} button p {{ color:transparent !important; }}"
            f".stApp .st-key-sw_{i} button:hover {{ transform:scale(1.12); border-color:#FFFFFF !important; box-shadow:0 0 0 3px #E36C0A !important; }}"
        )
    if ss.edit_open and ss.structured is not None:
        rules.append(".st-key-reader_wrap { margin-right:430px; transition:margin .15s; }")
    return "<style>" + "\n".join(rules) + "</style>"


# ---------------------------------------------------------------------------
# State helpers
# ---------------------------------------------------------------------------
def _sel_theme() -> Theme:
    return make_theme(ss.primary_color, ss.secondary_color)


def _sel_tuple() -> tuple[str, str]:
    t = _sel_theme()
    return (t.primary, t.secondary)


def _pal(t: tuple[str, str]) -> dict:
    return {"primary": t[0].upper(), "secondary": t[1].upper()}


def _apply_pending_state() -> None:
    """Widget-bound state can only change BEFORE its widgets are created, so changes are queued here."""
    if ss.pending_palette:
        p, s = ss.pending_palette
        ss.primary_color, ss.secondary_color = "#" + p, "#" + s
        ss.preset_choice = next((n for n, (pp, sp) in PRESETS.items() if (pp, sp) == (p, s)), "Custom")
        ss.pending_palette = None


def _pick_preset(name: str) -> None:
    p, s = PRESETS[name]
    ss.primary_color, ss.secondary_color = "#" + p, "#" + s
    ss.preset_choice = name


def _on_color_change() -> None:
    cur = (ss.primary_color.lstrip("#").upper(), ss.secondary_color.lstrip("#").upper())
    ss.preset_choice = next((n for n, (p, s) in PRESETS.items() if (p, s) == cur), "Custom")


def _toggle_edit() -> None:
    ss.edit_open = not ss.edit_open


def _queue(action: dict) -> None:
    ss.pending_action = action


def _goto(page: int) -> None:
    ss.goto_page = int(page)
    ss.goto_nonce += 1
    ss.current_page = int(page)


def _push_history() -> None:
    if ss.structured is not None:
        ss.history.append(ss.structured.model_dump_json())
        ss.history = ss.history[-25:]


def _rebuild(theme: Theme | None = None) -> None:
    """Full layout rebuild (DOCX + PDF) from the cached structured JSON — no extraction, no Gemini."""
    theme = theme or _sel_theme()
    doc: StructuredDocument = ss.structured
    doc.theme_primary, doc.theme_secondary = theme.primary, theme.secondary
    t0 = time.time()
    docx_path, pdf_path, engine = rebuild_outputs(doc, ss.stem, theme, export_pdf=ss.export_pdf)
    save_structured(doc, ss.stem)
    ss.docx_path = str(docx_path)
    ss.pdf_path = str(pdf_path) if pdf_path else None
    ss.engine = engine
    ss.page_map = build_page_map(pdf_path, doc) if pdf_path else None
    ss.docx_theme = (theme.primary, theme.secondary)
    ss.pdf_theme = (theme.primary, theme.secondary)
    ss.dirty = False
    ss.last_render_s = time.time() - t0


def _sync_docx() -> None:
    """Tier-2: build ONLY the DOCX with the selected palette (seconds, cached). The PDF preview stays live-recolored."""
    theme = _sel_theme()
    doc: StructuredDocument = ss.structured
    doc.theme_primary, doc.theme_secondary = theme.primary, theme.secondary
    ss.docx_path = str(build_docx_only(doc, ss.stem, theme))
    save_structured(doc, ss.stem)
    ss.docx_theme = (theme.primary, theme.secondary)


def _activate(structured: StructuredDocument, stem: str, docx_path, pdf_path, engine: str, theme: Theme) -> None:
    ss.structured = structured
    ss.stem = stem
    ss.docx_path = str(docx_path)
    ss.pdf_path = str(pdf_path) if pdf_path else None
    ss.engine = engine
    ss.page_map = build_page_map(pdf_path, structured) if pdf_path else None
    ss.chat, ss.history = [], []
    ss.dirty = False
    ss.qe_ver += 1
    ss.docx_theme = ss.pdf_theme = (theme.primary, theme.secondary)
    ss.pending_palette = (theme.primary, theme.secondary)
    ss.edit_open = False
    _goto(1)


def _open_project(json_path: Path) -> None:
    structured, stem = load_structured(json_path)
    theme = make_theme(structured.theme_primary, structured.theme_secondary)
    ss.structured, ss.stem = structured, stem
    _rebuild(theme)
    _activate(structured, stem, ss.docx_path, ss.pdf_path, ss.engine, theme)


def _undo() -> None:
    if not ss.history:
        return
    ss.structured = StructuredDocument.model_validate_json(ss.history.pop())
    theme = make_theme(ss.structured.theme_primary, ss.structured.theme_secondary)
    if (theme.primary, theme.secondary) != _sel_tuple():
        ss.pending_palette = (theme.primary, theme.secondary)
    _rebuild(theme)
    ss.qe_ver += 1


@st.cache_data(show_spinner=False)
def _read_bytes(path: str, mtime: float) -> bytes:
    return Path(path).read_bytes()


def _save_image_bytes(data: bytes, suffix: str) -> Path:
    img_dir = PROJECTS_DIR / ss.stem / "images"
    img_dir.mkdir(parents=True, exist_ok=True)
    out = img_dir / f"edit_{int(time.time() * 1000)}{suffix}"
    out.write_bytes(data)
    return out


# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
def _resolve_header_logo(candidates: tuple[str, ...], fallback: Path) -> Path:
    """Prefer clean studio logos in assets/, falling back to configured paths."""
    for name in candidates:
        p = ASSETS_DIR / name
        if p.exists():
            return p
    return fallback


@st.cache_data(show_spinner=False)
def _logo_data_uri(path_str: str, mtime: float) -> str:
    """Base64-encode a crisp PNG logo for zero-stretch flexbox hero rendering."""
    encoded = base64.b64encode(Path(path_str).read_bytes()).decode("ascii")
    return f"data:image/png;base64,{encoded}"


def _logo_html(path: Path, alt: str, fallback_text: str) -> str:
    if path.exists():
        uri = _logo_data_uri(str(path), path.stat().st_mtime)
        return f'<div class="studio-hero-logo-wrap"><img class="studio-hero-logo" src="{uri}" alt="{alt}"></div>'
    return f'<div class="studio-hero-logo-wrap"><span class="studio-logo-fallback">{fallback_text}</span></div>'


def _render_header() -> None:
    learn_logo = _resolve_header_logo(("aisect_learn_logo_clean.png", "aisect_learn_logo.png"), LOGO_PATH)
    india_logo = _resolve_header_logo(("aisect_india_logo_clean.png", "aisect_india_logo.png"), LOGO_INDIA_PATH)
    left_html = _logo_html(learn_logo, "AISECT Learn", "AISECT LEARN")
    right_html = _logo_html(india_logo, "AISECT India", "AISECT INDIA")
    st.markdown(
        f"""
        <header class="studio-hero">
            <div class="studio-hero-inner">
                <div class="studio-hero-left">
                    {left_html}
                    <div class="studio-hero-divider"></div>
                    <div class="studio-hero-text">
                        <div class="studio-hero-title-row">
                            <h1 class="studio-hero-title"><span class="hero-brand-blue">AISECT Learn</span> <span class="hero-brand-orange">Flip-Book Studio</span></h1>
                            <div class="studio-hero-pills">
                                <span class="hero-pill hero-pill-orange">AI-Powered</span>
                                <span class="hero-pill hero-pill-blue">A4 Print Ready</span>
                                <span class="hero-pill hero-pill-slate">● Live Preview</span>
                            </div>
                        </div>
                        <p class="studio-hero-subtitle">Automated AI E-Book Formatting, Live Palette Preview &amp; Interactive Page Editor</p>
                    </div>
                </div>
                {right_html}
            </div>
        </header>
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# Sidebar
# ---------------------------------------------------------------------------
def _render_sidebar() -> dict:
    out: dict = {"generate": False, "sources": [], "opts": {}, "open_project": None}
    with st.sidebar:
        input_files = list_input_files(INPUT_DIR)
        st.markdown(
            f'<div class="sidebar-card-hdr">'
            f'<div class="sidebar-card-top"><span class="sidebar-card-title">Manuscript Workspace</span>'
            f'<span class="status-pill status-pill-info">{len(input_files)} in /input</span></div>'
            f'<div class="sidebar-card-sub">Upload manuscripts or pick queued files to generate a flip-book.</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        uploads = st.file_uploader(
            "Drag & drop one or more manuscripts (.docx or legacy .doc)",
            accept_multiple_files=True,
            type=None,
            help="Legacy .doc files (and Word files with no extension) are converted to .docx automatically via MS Word or LibreOffice.",
        )
        picked = st.multiselect(
            "…or select from the /input folder (single or batch)",
            options=[p.name for p in input_files],
            placeholder="Choose files from /input",
        )

        selected_count = len(uploads or []) + len(picked)
        if selected_count:
            st.markdown(
                f'<div class="sidebar-card-sub" style="margin:.15rem 0 .45rem 0;">'
                f'<span class="status-pill status-pill-ready">● {selected_count} file(s) staged for build</span></div>',
                unsafe_allow_html=True,
            )

        with st.expander("⚙️ AI & export settings", expanded=False):
            key_in = st.text_input(
                "Gemini API key (optional override)",
                type="password",
                placeholder="Loaded from .env" if _get_api_key() else "Paste GEMINI_API_KEY…",
            )
            if key_in.strip():
                os.environ["GEMINI_API_KEY"] = key_in.strip()
            st.radio(
                "Structuring & Copilot engine",
                [ENGINE_AI, ENGINE_OFFLINE],
                key="engine_choice",
                help="Gemini structures the manuscript once and powers the Copilot chat. Offline mode uses deterministic heuristics.",
            )
            if _get_api_key():
                st.success("🔑 Gemini API key detected (.env)", icon=None)
            elif ss.engine_choice == ENGINE_AI:
                st.warning("No Gemini key found. Add GEMINI_API_KEY to your .env file or paste it above.")
            use_ai = ss.engine_choice == ENGINE_AI
            model_choice = st.selectbox("Structuring model", ["gemini-2.5-flash", "gemini-2.5-pro"], disabled=not use_ai)
            st.checkbox("Export Flip-Book PDF", key="export_pdf")
            st.caption("Copilot chat always uses gemini-2.5-flash.")

        with st.expander("🎨 Cover & title options"):
            subject = st.text_input("Subject name (cover & header)", placeholder="Auto-detect from manuscript")
            cover_style = st.selectbox("Cover design", list(COVER_LABELS), format_func=lambda k: COVER_LABELS[k])
            cover_img = st.file_uploader("Cover image (optional)", type=["png", "jpg", "jpeg"], key="gen_cover")

        out["generate"] = st.button(
            "Generate Flip-Book", type="primary", disabled=not bool(uploads or picked), **_stretch(st.button)
        )

        cached = list_cached_projects()
        if cached:
            with st.expander(f"📚 Resume a saved book ({len(cached)})"):
                choice = st.selectbox(
                    "Cached *_structured.json (no AI re-run)",
                    options=cached,
                    format_func=lambda p: p.name.replace("_structured.json", ""),
                )
                if st.button("Open in Studio", **_stretch(st.button)):
                    out["open_project"] = choice

        st.markdown(
            '<div class="sidebar-tip-box"><b>Studio Tip:</b> Colour palette swatches, <b>✏️ Edit Page</b>, and '
            '<b>DOCX / PDF</b> downloads live in the white toolbar directly above the reader.</div>',
            unsafe_allow_html=True,
        )

        sources: list[Path] = []
        UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
        for up in uploads or []:
            dst = UPLOADS_DIR / Path(up.name).name
            dst.write_bytes(up.getbuffer())
            sources.append(dst)
        by_name = {p.name: p for p in input_files}
        sources.extend(by_name[n] for n in picked if n in by_name)
        out["sources"] = sources
        out["opts"] = {
            "subject": subject.strip() or None,
            "cover_style": cover_style,
            "cover_img": cover_img,
            "model": model_choice,
            "use_ai": use_ai,
        }
    return out


# ---------------------------------------------------------------------------
# Generation
# ---------------------------------------------------------------------------
def _run_generate(sources: list[Path], opts: dict) -> None:
    theme = _sel_theme()
    cover_override = None
    if opts["cover_img"] is not None and len(sources) == 1:
        UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
        cp = UPLOADS_DIR / f"cover_{Path(opts['cover_img'].name).name}"
        cp.write_bytes(opts["cover_img"].getbuffer())
        cover_override = str(cp)

    results: list[dict] = []
    last_ok = None
    status = st.status("Generating flip-book…", expanded=True)
    bar = status.progress(0.0, text="Starting…")
    for fi, path in enumerate(sources):
        label = f"[{fi + 1}/{len(sources)}] {path.name}"
        if sniff_format(path) == "unknown":
            results.append({"name": path.name, "error": "Not a Word document (.docx / .doc)."})
            continue

        def _cb(stage: str, frac: float, message: str, _fi=fi, _label=label) -> None:
            bar.progress(min(1.0, (_fi + frac) / len(sources)), text=f"{_label} — {message}")

        try:
            res = run_full_pipeline(
                path,
                subject_override=opts["subject"] if len(sources) == 1 else None,
                cover_image_override=cover_override,
                model_name=opts["model"],
                use_ai=opts["use_ai"],
                export_pdf=ss.export_pdf,
                theme=theme,
                cover_style=opts["cover_style"],
                progress=_cb,
            )
            results.append({
                "name": path.name, "stem": res.stem, "docx": str(res.docx_path),
                "pdf": str(res.pdf_path) if res.pdf_path else None, "json": str(res.json_path),
            })
            last_ok = res
        except MissingApiKeyError as exc:
            status.update(label="Gemini API key missing", state="error")
            st.error(f"{exc} Add GEMINI_API_KEY to your .env, paste it in the sidebar, or switch to Offline mode.")
            return
        except Exception as exc:  # keep the batch going
            results.append({"name": path.name, "error": str(exc)})

    ss.batch_results = results
    if last_ok is not None:
        _activate(last_ok.structured, last_ok.stem, last_ok.docx_path, last_ok.pdf_path, last_ok.engine, theme)
        ok = sum(1 for r in results if "error" not in r)
        status.update(label=f"Done — {ok}/{len(sources)} file(s) formatted.", state="complete", expanded=False)
        st.rerun()
    else:
        status.update(label="No file could be processed", state="error")
        for r in results:
            if "error" in r:
                st.error(f"{r['name']}: {r['error']}")


# ---------------------------------------------------------------------------
# Queued actions (run at the top of a rerun, so the whole page renders with fresh state)
# ---------------------------------------------------------------------------
def _process_pending() -> None:
    act, ss.pending_action = ss.pending_action, None
    if not act or ss.structured is None:
        return
    kind = act["type"]
    if kind == "sync_docx":
        with st.spinner("Building DOCX with the selected palette…"):
            _sync_docx()
        st.toast("DOCX is ready — click ⬇ DOCX to save it.", icon="✅")
    elif kind == "sync_pdf":
        with st.spinner("Rendering the PDF with the selected palette (full export — large books take a while)…"):
            _rebuild(_sel_theme())
        st.toast("PDF is ready — click ⬇ PDF to save it.", icon="✅")
    elif kind == "chat":
        _handle_chat(act["prompt"])
    elif kind == "line_edit":
        _apply_line_edit(act)


def _handle_chat(prompt: str) -> None:
    ss.chat.append({"role": "user", "content": prompt})
    page_for_scope = 0 if chat_agent.has_explicit_target(prompt) else int(ss.current_page)
    with st.spinner("Copilot is editing your book…"):
        res = chat_agent.run_chat_edit(
            prompt, ss.structured, ss.chat[:-1], ss.page_map,
            ui_target="auto", ui_page=page_for_scope, use_ai=(ss.engine_choice == ENGINE_AI),
        )
        reply = res.reply
        if res.changed:
            _push_history()
            new_doc = res.structured
            theme = _sel_theme()
            if new_doc.theme_primary or new_doc.theme_secondary:
                theme = make_theme(new_doc.theme_primary or theme.primary, new_doc.theme_secondary or theme.secondary)
            if (theme.primary, theme.secondary) != _sel_tuple():
                ss.pending_palette = (theme.primary, theme.secondary)
            ss.structured = new_doc
            t0 = time.time()
            _rebuild(theme)
            reply += f"\n\n_Re-rendered in {time.time() - t0:.1f}s from the cached structure (no re-extraction)._"
            if res.focus_page:
                cap = ss.page_map.total_pages if ss.page_map else 999
                _goto(max(1, min(res.focus_page, cap)))
            ss.qe_ver += 1
    ss.chat.append({"role": "assistant", "content": reply, "changes": res.changes})


# ---------------------------------------------------------------------------
# Studio Action Bar
# ---------------------------------------------------------------------------
def _download_buttons(c_docx, c_pdf, where: str, full_labels: bool = False) -> None:
    """DOCX / PDF buttons. If the selected palette differs from the file on disk, the button first syncs (builds) it."""
    sel = _sel_tuple()
    lab_docx = "⬇ Download DOCX" if full_labels else "⬇ DOCX"
    lab_pdf = "⬇ Download PDF" if full_labels else "⬇ PDF"

    dp = Path(ss.docx_path) if ss.docx_path else None
    if dp and dp.exists() and ss.docx_theme == sel:
        c_docx.download_button(
            lab_docx, data=_read_bytes(str(dp), dp.stat().st_mtime), file_name=dp.name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="secondary", key=f"dl_docx_{where}_{dp.stat().st_mtime_ns}", **_stretch(st.download_button),
        )
    else:
        c_docx.button(
            "↻ " + lab_docx[2:], key=f"sync_docx_{where}", type="secondary",
            on_click=_queue, args=({"type": "sync_docx"},),
            help="Palette changed — click to build the DOCX with the new colours, then click again to download.",
            **_stretch(st.button),
        )

    pp = Path(ss.pdf_path) if ss.pdf_path else None
    if pp and pp.exists() and ss.pdf_theme == sel:
        c_pdf.download_button(
            lab_pdf, data=_read_bytes(str(pp), pp.stat().st_mtime), file_name=pp.name, mime="application/pdf",
            type="primary", key=f"dl_pdf_{where}_{pp.stat().st_mtime_ns}", **_stretch(st.download_button),
        )
    else:
        c_pdf.button(
            "↻ " + lab_pdf[2:], key=f"sync_pdf_{where}", type="primary",
            on_click=_queue, args=({"type": "sync_pdf"},),
            disabled=not ss.export_pdf,
            help="Palette changed — click to render the PDF with the new colours, then click again to download.",
            **_stretch(st.button),
        )


def _render_toolbar() -> None:
    sel = _sel_tuple()
    out_of_sync = ss.pdf_theme != sel
    with st.container(key="studio_bar", border=True):
        cols = st.columns([0.34, 0.34, 0.34, 0.34, 0.50, 0.50, 2.05, 1.32, 1.08, 1.08], vertical_alignment="center", gap="small")
        for i, name in enumerate(PRESETS):
            cols[i].button("●", key=f"sw_{i}", help=name, on_click=_pick_preset, args=(name,))
        cols[4].color_picker("Primary", key="primary_color", on_change=_on_color_change, help="Primary colour (headers, H1, banners)")
        cols[5].color_picker("Secondary", key="secondary_color", on_change=_on_color_change, help="Secondary colour (H2, tables, accents)")
        total = ss.page_map.total_pages if ss.page_map else "?"
        state = "🎨 live preview · click ↻ to export" if out_of_sync else "✓ palette applied"
        cols[6].markdown(
            f'<div class="bar-status">'
            f'<div class="bar-status-top"><span class="bar-preset-name">{ss.preset_choice}</span>'
            f'<span class="bar-page-chip">Page {ss.current_page} / {total}</span></div>'
            f'<div class="bar-state-sub">{state}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        cols[7].button(
            "✏️ Edit Page", key="btn_edit", on_click=_toggle_edit,
            type="primary" if ss.edit_open else "secondary", help="Edit the headings, paragraphs and bullets of the page you are viewing",
            **_stretch(st.button),
        )
        _download_buttons(cols[8], cols[9], "bar")


# ---------------------------------------------------------------------------
# Reader tab + inline "Edit Page" drawer
# ---------------------------------------------------------------------------
def _page_items(page: int) -> list[dict]:
    """Editable lines of the page currently shown in the reader."""
    doc: StructuredDocument = ss.structured
    pm = ss.page_map
    info = pm.get(page) if pm else None
    items: list[dict] = []
    if page == 1 or (info and info.kind == "cover"):
        items.append({"id": "cover", "kind": "cover", "label": "Cover — subject title", "text": doc.subject_title})
        return items
    if not info or info.kind != "chapter":
        return items
    ci = next((i for i, c in enumerate(doc.chapters) if c.chapter_number == info.chapter_number), None)
    if ci is None:
        return items
    ch = doc.chapters[ci]
    if info.section == "separator":
        items.append({"id": f"ct{ci}", "kind": "chapter_title", "ci": ci, "label": "Chapter title", "text": ch.chapter_title})
    for bi in info.block_indices:
        if not (0 <= bi < len(ch.blocks)):
            continue
        b = ch.blocks[bi]
        prev = (b.text or b.caption or b.title or "").replace("\n", " ")[:46]
        if b.block_type in TEXT_TYPES:
            items.append({"id": f"b{ci}_{bi}", "kind": "block", "ci": ci, "bi": bi, "color": b.text_color,
                          "label": f"{b.block_type.upper()} · {prev}", "text": b.text})
        elif b.block_type == "callout":
            items.append({"id": f"co{ci}_{bi}", "kind": "callout_title", "ci": ci, "bi": bi,
                          "label": f"BOX TITLE · {prev}", "text": b.title or ""})
        elif b.block_type in ("image", "table"):
            items.append({"id": f"ca{ci}_{bi}", "kind": "caption", "ci": ci, "bi": bi,
                          "label": f"{b.block_type.upper()} CAPTION · {prev}", "text": b.caption or ""})
    if info.section == "objectives":
        items.append({"id": f"lo{ci}", "kind": "objectives", "ci": ci, "label": "Learning objectives (one per line)", "text": "\n".join(ch.learning_objectives)})
    if info.section == "summary":
        items.append({"id": f"su{ci}", "kind": "summary", "ci": ci, "label": "Chapter summary (blank line between paragraphs)", "text": "\n\n".join(ch.summary_paragraphs)})
    if info.section == "questions":
        items.append({"id": f"rq{ci}", "kind": "questions", "ci": ci, "label": "Review questions (one per line)", "text": "\n".join(ch.review_questions)})
    return items


def _queue_line_edit(item: dict, txt_key: str, use_key: str, col_key: str) -> None:
    ss.pending_action = {
        "type": "line_edit",
        "item": item,
        "text": ss.get(txt_key, item["text"]),
        "use_col": bool(ss.get(use_key, False)),
        "col": ss.get(col_key, "#124395"),
    }


def _apply_line_edit(act: dict) -> None:
    it, text = act["item"], act["text"]
    doc: StructuredDocument = ss.structured
    page = ss.current_page
    _push_history()
    kind, ci, bi = it["kind"], it.get("ci"), it.get("bi")
    try:
        if kind == "cover":
            doc.subject_title = text.strip() or doc.subject_title
        elif kind == "chapter_title":
            ch = doc.chapters[ci]
            ch.chapter_title = text.strip() or ch.chapter_title
            ch.completion_banner = f"Hurray! You Have Finished Chapter {ch.chapter_number}: {ch.chapter_title}"
        elif kind == "block":
            blk = doc.chapters[ci].blocks[bi]
            blk.text = text.strip() or blk.text
            blk.text_color = act["col"].lstrip("#").upper() if act["use_col"] else None
        elif kind == "callout_title":
            blk = doc.chapters[ci].blocks[bi]
            blk.title = text.strip() or blk.title
        elif kind == "caption":
            blk = doc.chapters[ci].blocks[bi]
            blk.caption = text.strip() or blk.caption
        elif kind == "objectives":
            doc.chapters[ci].learning_objectives = [x.strip() for x in text.splitlines() if x.strip()] or doc.chapters[ci].learning_objectives
        elif kind == "summary":
            doc.chapters[ci].summary_paragraphs = [x.strip() for x in text.split("\n\n") if x.strip()] or doc.chapters[ci].summary_paragraphs
        elif kind == "questions":
            doc.chapters[ci].review_questions = [x.strip() for x in text.splitlines() if x.strip()] or doc.chapters[ci].review_questions
        if ci is not None:
            ch = doc.chapters[ci]
            ch.blocks = _apply_hierarchical_numbering(ch.chapter_number, ch.blocks)
    except (IndexError, TypeError):
        ss.history.pop()
        st.toast("That line no longer exists — the page changed. Please reselect it.", icon="⚠️")
        return
    with st.spinner("Re-rendering the preview…"):
        _rebuild(_sel_theme())
    ss.qe_ver += 1
    _goto(page)
    st.toast("Line updated — preview refreshed.", icon="✅")


def _render_edit_drawer() -> None:
    page = int(ss.current_page)
    items = _page_items(page)
    v = ss.qe_ver
    with st.container(key="edit_drawer"):
        h1, h2 = st.columns([4, 1], vertical_alignment="center")
        h1.markdown(f"**✏️ Edit page {page}**")
        h2.button("✕", key="edit_close", on_click=_toggle_edit, help="Close")
        if ss.page_map is None:
            st.info("Page detection needs the PDF preview. Enable *Export Flip-Book PDF* in the sidebar.")
            return
        info = ss.page_map.get(page)
        if info and info.kind == "toc":
            st.info("This is the Table of Contents — it is generated from chapter headings. Edit a heading on its own page to change it.")
            return
        if not items:
            st.info("No editable text was detected on this page. Navigate to a content page, or use the Quick-Edit tab.")
            return
        idx = st.selectbox("Line to edit", list(range(len(items))), format_func=lambda i: items[i]["label"], key=f"ed_sel_{page}_{v}")
        it = items[idx]
        txt_key, use_key, col_key = f"ed_txt_{page}_{it['id']}_{v}", f"ed_uc_{page}_{it['id']}_{v}", f"ed_co_{page}_{it['id']}_{v}"
        st.text_area("Text", value=it["text"], height=240 if it["kind"] in ("block", "summary", "objectives", "questions") else 90, key=txt_key)
        if it["kind"] == "block":
            c1, c2 = st.columns([1, 1], vertical_alignment="center")
            c1.checkbox("Custom colour", value=bool(it.get("color")), key=use_key)
            c2.color_picker("Colour", value=("#" + it["color"]) if it.get("color") else "#" + _sel_theme().secondary, key=col_key, label_visibility="collapsed")
        st.button("Apply Line Edit", type="primary", key=f"ed_apply_{page}_{it['id']}_{v}", on_click=_queue_line_edit,
                  args=(it, txt_key, use_key, col_key), **_stretch(st.button))
        st.caption("Re-renders the book from the cached structure (no re-extraction, no Gemini). Refresh time depends on your PDF engine.")


def _render_reader_tab() -> None:
    _render_toolbar()
    with st.container(key="reader_wrap"):
        pdf_str = ss.pdf_path
        if not pdf_str or not Path(pdf_str).exists():
            st.info("No PDF available. Enable **Export Flip-Book PDF** in the sidebar (AI & export settings), then apply any edit to render it.")
        else:
            sel = _sel_theme()
            try:
                render_viewer(
                    pdf_str,
                    start_page=ss.current_page,
                    goto_page=ss.goto_page,
                    goto_nonce=ss.goto_nonce,
                    mode=ss.view_mode,
                    pal_from=_pal(ss.pdf_theme),
                    pal_to=_pal((sel.primary, sel.secondary)),
                    accent_primary=sel.primary_css,
                    accent_secondary=sel.secondary_css,
                    height=VIEWER_HEIGHT,
                )
            except Exception as exc:  # component could not be served -> static fallback (no live recolor / page tracking)
                st.warning(f"Interactive viewer unavailable ({exc}); showing the static reader.")
                html = build_viewer_html(_read_bytes(pdf_str, Path(pdf_str).stat().st_mtime), ss.current_page, ss.view_mode,
                                         sel.primary_css, sel.secondary_css)
                if hasattr(st, "iframe"):
                    st.iframe(html, height=VIEWER_HEIGHT)
                else:
                    import streamlit.components.v1 as components
                    components.html(html, height=VIEWER_HEIGHT, scrolling=False)
    if ss.edit_open:
        _render_edit_drawer()


# ---------------------------------------------------------------------------
# Quick-Edit tab
# ---------------------------------------------------------------------------
def _blk_label(i: int, b: ContentBlock) -> str:
    prev = (b.text or b.caption or b.title or "").replace("\n", " ")[:58]
    return f"[{i}] {b.block_type.upper()} · {prev}"


def _commit_edit(renumber_chapter: int | None = None) -> None:
    if renumber_chapter is not None:
        ch = next(c for c in ss.structured.chapters if c.chapter_number == renumber_chapter)
        ch.blocks = _apply_hierarchical_numbering(ch.chapter_number, ch.blocks)
    ss.dirty = True
    ss.qe_ver += 1
    st.rerun()


def _qe_cover(doc: StructuredDocument) -> None:
    v = ss.qe_ver
    st.markdown("**Cover & book settings**")
    subj = st.text_input("Subject title (cover, header, footer)", value=doc.subject_title, key=f"qe_subj_{v}")
    styles = list(COVER_LABELS)
    style = st.radio(
        "Cover design", styles, index=styles.index(doc.cover_style) if doc.cover_style in styles else 0,
        format_func=lambda k: COVER_LABELS[k], key=f"qe_style_{v}",
    )
    cov = st.file_uploader("Replace cover image (optional)", type=["png", "jpg", "jpeg"], key=f"qe_cov_{v}")
    if doc.cover_image_path and Path(doc.cover_image_path).exists():
        st.image(doc.cover_image_path, caption="Current cover image", width=220)
    if st.button("💾 Save cover settings", key=f"qe_cover_save_{v}"):
        _push_history()
        doc.subject_title = subj.strip() or doc.subject_title
        doc.cover_style = style
        if cov is not None:
            doc.cover_image_path = str(_save_image_bytes(cov.getvalue(), Path(cov.name).suffix or ".png"))
        _commit_edit()


def _qe_chapter_details(doc: StructuredDocument, ci: int) -> None:
    v = ss.qe_ver
    ch = doc.chapters[ci]
    with st.expander("Chapter title, learning objectives, summary & review questions"):
        title = st.text_input("Chapter title", value=ch.chapter_title, key=f"qe_ct_{ci}_{v}")
        objs = st.text_area("Learning objectives (one per line)", value="\n".join(ch.learning_objectives), height=130, key=f"qe_lo_{ci}_{v}")
        summ = st.text_area("Chapter summary (separate paragraphs with a blank line)", value="\n\n".join(ch.summary_paragraphs), height=170, key=f"qe_su_{ci}_{v}")
        rq = st.text_area("Review questions (one per line)", value="\n".join(ch.review_questions), height=130, key=f"qe_rq_{ci}_{v}")
        if st.button("💾 Save chapter details", key=f"qe_cd_save_{ci}_{v}"):
            _push_history()
            ch.chapter_title = title.strip() or ch.chapter_title
            ch.completion_banner = f"Hurray! You Have Finished Chapter {ch.chapter_number}: {ch.chapter_title}"
            ch.learning_objectives = [x.strip() for x in objs.splitlines() if x.strip()] or ch.learning_objectives
            ch.summary_paragraphs = [x.strip() for x in summ.split("\n\n") if x.strip()] or ch.summary_paragraphs
            ch.review_questions = [x.strip() for x in rq.splitlines() if x.strip()] or ch.review_questions
            _commit_edit()


def _qe_block_editor(doc: StructuredDocument, ci: int) -> None:
    v = ss.qe_ver
    ch = doc.chapters[ci]
    if not ch.blocks:
        st.info("This chapter has no content blocks yet.")
        return

    sel_key = f"qe_blk_{ci}"
    if ss.pending_qe_block and ss.pending_qe_block[0] == ci:
        ss[sel_key] = ss.pending_qe_block[1]
        ss.pending_qe_block = None
    headings_only = st.checkbox("Show headings only", key=f"qe_ho_{ci}")
    indices = [i for i, b in enumerate(ch.blocks) if (not headings_only or b.block_type in ("h1", "h2", "h3", "h4"))] or list(range(len(ch.blocks)))
    if ss.get(sel_key) not in indices:
        ss[sel_key] = indices[0]
    bi = st.selectbox("Pick a section / block to edit", indices, format_func=lambda i: _blk_label(i, ch.blocks[i]), key=sel_key)
    blk = ch.blocks[bi]
    k = f"{ci}_{bi}_{v}"

    st.markdown(f"**Editing block [{bi}] — {blk.block_type.upper()}**")
    nv: dict = {}

    if blk.block_type in TEXT_TYPES:
        nv["block_type"] = st.selectbox("Block type", TEXT_TYPES, index=TEXT_TYPES.index(blk.block_type), key=f"qe_bt_{k}")
        nv["text"] = st.text_area("Text", value=blk.text, height=220 if blk.block_type == "body" else 90, key=f"qe_tx_{k}")
        use_col = st.checkbox("Custom text colour", value=bool(blk.text_color), key=f"qe_uc_{k}")
        col = st.color_picker(
            "Colour", value=("#" + blk.text_color) if blk.text_color else ("#" + _sel_theme().secondary),
            key=f"qe_co_{k}", disabled=not use_col,
        )
        nv["text_color"] = col.lstrip("#").upper() if use_col else None
    elif blk.block_type == "callout":
        nv["title"] = st.text_input("Box title", value=blk.title or "", key=f"qe_ti_{k}")
        nv["callout_style"] = st.radio(
            "Box style", ["infographic", "keypoints"], index=0 if (blk.callout_style or "infographic") == "infographic" else 1,
            horizontal=True, key=f"qe_cs_{k}",
        )
        nv["items"] = [x.strip() for x in st.text_area("Items (one per line)", value="\n".join(blk.items), height=150, key=f"qe_it_{k}").splitlines() if x.strip()]
    elif blk.block_type == "image":
        if blk.image_path and Path(blk.image_path).exists():
            st.image(blk.image_path, width=320)
        if blk.is_low_res or blk.is_placeholder_diagram:
            st.warning("Low-resolution / placeholder figure — it renders as a dashed placeholder box. Swap in a high-res image below.")
        nv["caption"] = st.text_input("Caption (figure number is added automatically)", value=blk.caption or "", key=f"qe_ca_{k}")
        nv["swap"] = st.file_uploader("Swap image (PNG / JPG)", type=["png", "jpg", "jpeg"], key=f"qe_sw_{k}")
    elif blk.block_type == "table":
        nv["caption"] = st.text_input("Table caption", value=blk.caption or "", key=f"qe_ca_{k}")
        rows = blk.table_data or [[""]]
        ncols = max(len(r) for r in rows)
        df = pd.DataFrame([r + [""] * (ncols - len(r)) for r in rows], columns=[f"Col {i + 1}" for i in range(ncols)])
        st.caption("Row 1 is rendered as the header row.")
        nv["df"] = st.data_editor(df, num_rows="dynamic", key=f"qe_df_{k}")
    else:
        st.info("This block type has no editable fields.")

    b1, b2 = st.columns(2)
    if b1.button("💾 Save block", key=f"qe_save_{k}", type="primary"):
        _push_history()
        target = ss.structured.chapters[ci].blocks[bi]
        if target.block_type in TEXT_TYPES:
            target.block_type = nv["block_type"]
            target.text = nv["text"].strip()
            target.text_color = nv["text_color"]
        elif target.block_type == "callout":
            target.title = nv["title"].strip() or "Key Concepts"
            target.callout_style = nv["callout_style"]
            target.items = nv["items"] or target.items
        elif target.block_type == "image":
            target.caption = nv["caption"].strip() or target.caption
            swap = nv.get("swap")
            if swap is not None:
                path = _save_image_bytes(swap.getvalue(), Path(swap.name).suffix or ".png")
                with Image.open(path) as im:
                    target.image_width_px, target.image_height_px = im.size
                target.image_path = str(path)
                target.is_low_res = (target.image_width_px or 0) < IMAGE_MIN_RES_WIDTH_PX
                target.is_placeholder_diagram = False
        elif target.block_type == "table":
            target.caption = nv["caption"].strip() or target.caption
            target.table_data = nv["df"].fillna("").astype(str).values.tolist() or target.table_data
        _commit_edit(ch.chapter_number)

    if b2.button("🗑 Delete block", key=f"qe_del_{k}"):
        _push_history()
        ss.structured.chapters[ci].blocks.pop(bi)
        remaining = len(ss.structured.chapters[ci].blocks)
        ss.pending_qe_block = (ci, max(0, min(bi, remaining - 1)))
        _commit_edit(ch.chapter_number)

    st.markdown("**Insert a new block after this one**")
    i1, i2 = st.columns([2, 1], vertical_alignment="bottom")
    ins_type = i1.selectbox("New block type", INSERT_TYPES, key=f"qe_ins_type_{k}")
    if i2.button("➕ Insert", key=f"qe_ins_{k}"):
        _push_history()
        if ins_type == "callout":
            new = ContentBlock(block_type="callout", title="Key Concepts", callout_style="infographic",
                               items=["First key point", "Second key point", "Third key point"])
        else:
            new = ContentBlock(block_type=ins_type, text="New text — select this block to edit")  # type: ignore[arg-type]
        ss.structured.chapters[ci].blocks.insert(bi + 1, new)
        ss.pending_qe_block = (ci, bi + 1)
        _commit_edit(ch.chapter_number)


def _render_quick_edit() -> None:
    doc: StructuredDocument = ss.structured
    top1, top2, top3 = st.columns([2.2, 1.6, 0.9], vertical_alignment="center")
    with top1:
        if ss.dirty:
            st.markdown('<span class="dirty-flag">● Unsaved layout changes — apply to refresh the preview</span>', unsafe_allow_html=True)
        else:
            st.caption("Edits are staged instantly; click **Apply & re-export** to rebuild DOCX + PDF.")
    with top2:
        if st.button("⚡ Apply & re-export", type="primary", key="qe_apply", **_stretch(st.button)):
            with st.spinner("Re-exporting DOCX + PDF…"):
                _rebuild()
            st.rerun()
    with top3:
        if st.button("↶ Undo", disabled=not ss.history, key="qe_undo", **_stretch(st.button)):
            with st.spinner("Restoring previous version…"):
                _undo()
            st.rerun()

    labels = ["📕 Cover & book settings"] + [f"Chapter {c.chapter_number}: {c.chapter_title}" for c in doc.chapters]
    sel = st.selectbox("Choose what to edit", list(range(len(labels))), format_func=lambda i: labels[i], key="qe_scope")
    st.divider()
    if sel == 0:
        _qe_cover(doc)
    else:
        _qe_chapter_details(doc, sel - 1)
        _qe_block_editor(doc, sel - 1)


# ---------------------------------------------------------------------------
# Outline tab
# ---------------------------------------------------------------------------
def _render_outline() -> None:
    structured: StructuredDocument = ss.structured
    c1, c2, c3, c4 = st.columns(4)
    total_h1 = sum(1 for ch in structured.chapters for b in ch.blocks if b.block_type == "h1")
    total_imgs = sum(1 for ch in structured.chapters for b in ch.blocks if b.block_type == "image")
    low_res = sum(1 for ch in structured.chapters for b in ch.blocks if b.block_type == "image" and b.is_low_res)
    for col, label, value in (
        (c1, "Chapters", len(structured.chapters)),
        (c2, "1.1 Sections", total_h1),
        (c3, "Figures (low-res)", f"{total_imgs} ({low_res})"),
        (c4, "Structuring engine", structured.model_name or "—"),
    ):
        col.markdown(f'<div class="stat-card"><div class="stat-label">{label}</div><div class="stat-value">{value}</div></div>', unsafe_allow_html=True)

    for ch in structured.chapters:
        with st.expander(f"Chapter {ch.chapter_number}: {ch.chapter_title}", expanded=(ch.chapter_number == 1)):
            tag = " *(AI-generated)*" if ch.objectives_generated_by_ai else ""
            st.markdown(f"**Learning objectives{tag}:**")
            for obj in ch.learning_objectives:
                st.markdown(f"- {obj}")
            heads = [b for b in ch.blocks if b.block_type in ("h1", "h2", "h3", "h4")]
            if heads:
                st.markdown("**Section hierarchy:**")
                pad = {"h1": 0, "h2": 1, "h3": 2, "h4": 3}
                for h in heads:
                    st.markdown("&nbsp;" * 4 * pad[h.block_type] + f"• `{h.block_type.upper()}` — {h.text}", unsafe_allow_html=True)
            st.caption(
                f"Summary paragraphs: {len(ch.summary_paragraphs)} | Review questions: {len(ch.review_questions)} | "
                f"MCQs: {len(ch.mcqs)} | Callout boxes: {sum(1 for b in ch.blocks if b.block_type == 'callout')}"
            )
    st.divider()
    st.markdown('<div class="section-badge">Downloads</div>', unsafe_allow_html=True)
    d1, d2 = st.columns(2)
    _download_buttons(d1, d2, "outline", full_labels=True)
    if ss.batch_results and len(ss.batch_results) > 1:
        st.markdown('<div class="section-badge">Batch results</div>', unsafe_allow_html=True)
        for r in ss.batch_results:
            if "error" in r:
                st.error(f"{r['name']}: {r['error']}")
            else:
                st.success(f"{r['name']} → {Path(r['docx']).name}" + (f", {Path(r['pdf']).name}" if r.get("pdf") else ""))
        st.caption("Every batch output is saved in /output. Use *Resume a saved book* in the sidebar to open any of them.")


# ---------------------------------------------------------------------------
# Floating AISECT Copilot (bottom-right popover)
# ---------------------------------------------------------------------------
def _queue_chat_from_form() -> None:
    text = (ss.get("copilot_text") or "").strip()
    if text:
        ss.pending_action = {"type": "chat", "prompt": text}


def _render_copilot() -> None:
    kwargs = {"key": "copilot_pop"} if "key" in inspect.signature(st.popover).parameters else {}
    with st.container(key="copilot_float"):
        with st.popover("✨ AISECT Copilot", **kwargs):
            st.markdown("**✨ AISECT Copilot**")
            if ss.structured is None:
                st.caption("Generate or open a book first, then ask Copilot to edit any page.")
                return
            page = int(ss.current_page)
            info = ss.page_map.get(page) if ss.page_map else None
            where = "front cover" if page == 1 else (f"Chapter {info.chapter_number}" if info and info.chapter_number else "front matter")
            engine = "Gemini" if (ss.engine_choice == ENGINE_AI and _get_api_key()) else "offline rules"
            st.caption(f"Viewing **page {page}** ({where}) · engine: {engine}. Mention a page, chapter or the cover to override.")

            box = st.container(height=300, border=True)
            with box:
                if not ss.chat:
                    st.caption("Try:")
                    for i, ex in enumerate(CHAT_EXAMPLES):
                        st.button(ex, key=f"chip_{i}", on_click=_queue, args=({"type": "chat", "prompt": ex},), **_stretch(st.button))
                    if engine == "offline rules":
                        st.warning("Offline mode: only heading colours and cover redesigns. Add a Gemini key for full edits.")
                for m in ss.chat:
                    with st.chat_message(m["role"]):
                        st.markdown(m["content"])
                        if m.get("changes"):
                            st.caption("• " + "\n• ".join(m["changes"][:6]))

            with st.form("copilot_form", clear_on_submit=True):
                st.text_input("Ask Copilot", key="copilot_text", label_visibility="collapsed",
                              placeholder="e.g. Shorten summary on current page")
                st.form_submit_button("Send ➤", type="primary", on_click=_queue_chat_from_form, **_stretch(st.form_submit_button))
            u1, u2 = st.columns(2)
            u1.button("↶ Undo last edit", disabled=not ss.history, key="chat_undo", on_click=lambda: _queue({"type": "undo"}), **_stretch(st.button))
            u2.button("🧹 Clear chat", disabled=not ss.chat, key="chat_clear", on_click=lambda: ss.update(chat=[]), **_stretch(st.button))


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> None:
    _apply_pending_state()

    # Page the user is currently looking at (reported by the viewer component)
    v = ss.get("flipbook_viewer")
    if isinstance(v, dict):
        ss.current_page = int(v.get("page") or 1)
        ss.view_mode = v.get("mode") or ss.view_mode

    st.markdown(_STATIC_CSS, unsafe_allow_html=True)
    st.markdown(_dynamic_css(), unsafe_allow_html=True)
    _render_header()
    side = _render_sidebar()

    if side["open_project"] is not None:
        with st.spinner("Opening saved book…"):
            _open_project(side["open_project"])
        st.rerun()

    if side["generate"] and side["sources"]:
        _run_generate(side["sources"], side["opts"])

    if ss.pending_action and ss.pending_action.get("type") == "undo":
        ss.pending_action = None
        with st.spinner("Restoring previous version…"):
            _undo()
        ss.chat.append({"role": "assistant", "content": "Reverted to the previous version."})
    _process_pending()

    if ss.structured is None:
        st.markdown(
            '<div class="welcome-grid">'
            '<div class="kpi-card kpi-orange">'
            '<div><div class="kpi-top"><span class="kpi-tag">Ingestion</span><span class="kpi-icon kpi-icon-orange">📄</span></div>'
            '<div class="kpi-title" style="margin-top:.45rem;">DOCX &amp; Legacy .DOC</div>'
            '<div class="kpi-sub">Automatic extraction preserving paragraphs, tables &amp; figures.</div></div>'
            '<div class="kpi-bar"><span></span></div>'
            "</div>"
            '<div class="kpi-card kpi-blue">'
            '<div><div class="kpi-top"><span class="kpi-tag">AI Enrichment</span><span class="kpi-icon kpi-icon-blue">✨</span></div>'
            '<div class="kpi-title" style="margin-top:.45rem;">Gemini Structuring</div>'
            '<div class="kpi-sub">Chapter-by-chapter headings, objectives, summaries &amp; MCQs.</div></div>'
            '<div class="kpi-bar"><span></span></div>'
            "</div>"
            '<div class="kpi-card kpi-orange">'
            '<div><div class="kpi-top"><span class="kpi-tag">Theme Studio</span><span class="kpi-icon kpi-icon-orange">🎨</span></div>'
            '<div class="kpi-title" style="margin-top:.45rem;">Live Palette Recolor</div>'
            '<div class="kpi-sub">Instant preview switching &amp; inline page-by-page editing.</div></div>'
            '<div class="kpi-bar"><span></span></div>'
            "</div>"
            '<div class="kpi-card kpi-blue">'
            '<div><div class="kpi-top"><span class="kpi-tag">Export Standard</span><span class="kpi-icon kpi-icon-blue">📘</span></div>'
            '<div class="kpi-title" style="margin-top:.45rem;">A4 Print Flip-Book</div>'
            '<div class="kpi-sub">Synchronized DOCX &amp; high-fidelity PDF outputs in /output.</div></div>'
            '<div class="kpi-bar"><span></span></div>'
            "</div>"
            "</div>"
            '<div class="empty-state">'
            "<h3>Welcome to the AISECT Learn Flip-Book Studio</h3>"
            "<p>Drag &amp; drop a manuscript (<b>.docx</b> or legacy <b>.doc</b>) in the left sidebar, or select queued files from <code>/input</code>, "
            "then click <b>Generate Flip-Book</b>.<br>You can also reopen any saved book directly without re-running Gemini.</p>"
            '<div class="empty-steps">'
            '<span class="empty-step"><b>1.</b> Upload / Select Manuscript</span>'
            '<span class="empty-step"><b>2.</b> Generate A4 Flip-Book</span>'
            '<span class="empty-step"><b>3.</b> Live Recolor, Edit &amp; Download</span>'
            "</div>"
            "</div>",
            unsafe_allow_html=True,
        )
    else:
        tab_read, tab_edit, tab_outline = st.tabs(["📖 Flip-Book Reader", "✏️ Quick-Edit", "🗂 Outline & Downloads"])
        with tab_read:
            _render_reader_tab()
        with tab_edit:
            _render_quick_edit()
        with tab_outline:
            _render_outline()

    _render_copilot()


main()
