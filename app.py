"""
Atlantic Packaging — Invoice Tools  v3.0
• Invoice Splitter   : Split batch PDFs into individual invoice PDFs
• Invoice Matcher    : Match invoices with POs, flatten & merge into single PDFs
• Invoice Codifier   : GL / Cost-Centre stamp on invoice PDFs
"""

import streamlit as st
import pdfplumber
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from io import BytesIO
import zipfile
import re
import copy
import json
import base64
import os
import requests
import shutil
import subprocess
import tempfile
import pandas as pd
from datetime import date, datetime, timedelta
import openpyxl
from PIL import Image, ImageDraw

# ── Optional OCR support ──────────────────────────────────────────────────────
try:
    import pytesseract
    from pdf2image import convert_from_bytes
    OCR_AVAILABLE = True
except ImportError:
    OCR_AVAILABLE = False

# ── Optional pikepdf support (needed for Invoice Matcher) ─────────────────────
try:
    import pikepdf
    PIKEPDF_AVAILABLE = True
except ImportError:
    PIKEPDF_AVAILABLE = False

# ── Optional Ghostscript support (font-subsets split invoices) ────────────────
GHOSTSCRIPT_PATH = shutil.which("gs")

# ─────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Atlantic — Invoice Tools",
    layout="wide",
    page_icon="📄",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# DEFAULT DATA
# ─────────────────────────────────────────────────────────────────────────────
DEFAULT_PROVEEDORES = [
    {"prefijo": "ML", "vendor": "0101000430", "cc": "ML01"},
    {"prefijo": "EV", "vendor": "0101002430", "cc": "EV01"},
    {"prefijo": "MV", "vendor": "0101002220", "cc": "MV01"},
    {"prefijo": "MF", "vendor": "0101000430", "cc": "MF01"},
    {"prefijo": "MS", "vendor": "0101000430", "cc": "MS01"},
    {"prefijo": "MD", "vendor": "0101002430", "cc": "EV01"},
]

DEFAULT_GL_CODES = [
    {"codigo": "CM1023", "gl": "300052"}, {"codigo": "CM1026", "gl": "300051"},
    {"codigo": "CM1030", "gl": "300052"}, {"codigo": "CM1036", "gl": "300052"},
    {"codigo": "KGLB35", "gl": "300051"}, {"codigo": "LB2032", "gl": "300051"},
    {"codigo": "LB2035", "gl": "300051"}, {"codigo": "LB2042", "gl": "300051"},
    {"codigo": "LB2052", "gl": "300051"}, {"codigo": "PL2030", "gl": "300051"},
    {"codigo": "PRCM23", "gl": "300052"}, {"codigo": "WT56",   "gl": "300054"},
    {"codigo": "PRCM30", "gl": "300052"}, {"codigo": "CAWT33", "gl": "300054"},
    {"codigo": "KGLB42", "gl": "300051"}, {"codigo": "MDLU36", "gl": "300052"},
    {"codigo": "CAWT41", "gl": "300054"}, {"codigo": "CSLB42", "gl": "300051"},
    {"codigo": "003514", "gl": "300041"}, {"codigo": "003022", "gl": "300041"},
    {"codigo": "003502", "gl": "300041"}, {"codigo": "003024", "gl": "300041"},
    {"codigo": "DTCM23", "gl": "300052"}, {"codigo": "NDCM30", "gl": "300052"},
    {"codigo": "DTCM30", "gl": "300052"}, {"codigo": "LB2056", "gl": "300051"},
    {"codigo": "CM1033", "gl": "300052"}, {"codigo": "CAWT36", "gl": "300054"},
    {"codigo": "MDLU23", "gl": "300052"}, {"codigo": "CAWT25", "gl": "300054"},
    {"codigo": "003660", "gl": "300041"}, {"codigo": "003500", "gl": "300041"},
    {"codigo": "003771", "gl": "300041"}, {"codigo": "003021", "gl": "300041"},
    {"codigo": "001119", "gl": "300041"}, {"codigo": "002480", "gl": "300041"},
    {"codigo": "003675", "gl": "300041"}, {"codigo": "003501", "gl": "300041"},
    {"codigo": "003727", "gl": "300041"}, {"codigo": "003728", "gl": "300041"},
    {"codigo": "003729", "gl": "300041"}, {"codigo": "001777", "gl": "300041"},
    {"codigo": "002020", "gl": "300041"}, {"codigo": "002728", "gl": "300041"},
    {"codigo": "001912", "gl": "300041"}, {"codigo": "003366", "gl": "300041"},
    {"codigo": "003166", "gl": "300041"}, {"codigo": "002481", "gl": "300041"},
    {"codigo": "003691", "gl": "300041"}, {"codigo": "002488", "gl": "300041"},
    {"codigo": "003607", "gl": "300041"}, {"codigo": "002901", "gl": "300041"},
    {"codigo": "NDCM23", "gl": "300052"}, {"codigo": "WT36",   "gl": "300054"},
    {"codigo": "WT26",   "gl": "300054"}, {"codigo": "WT42",   "gl": "300054"},
    {"codigo": "WT31",   "gl": "300054"},
    {"codigo": "EPCM26", "gl": "300051"}, {"codigo": "EPCM22", "gl": "300052"},
    {"codigo": "EPCM27", "gl": "300052"}, {"codigo": "HP2030", "gl": "300051"},
]

DEFAULT_USERS = ["ROC", "MLE", "PD"]
VENDOR_EXCEPCION = "0101000390"

# Transport Bourret always codes to the same AP vendor — only GL / CC vary,
# and only for the occasional exception invoice.
BOURRET_VENDOR     = "0402000870"
BOURRET_GL_OPTIONS = ["315001", "975001"]
BOURRET_CC_OPTIONS = ["EV01", "ML01", "MV01"]
# Invoices totalling exactly this amount always code the same way — applied
# automatically, no manual GL/CC selection needed. Any other total still
# needs the batch GL/CC (or a per-file exception) confirmed as before.
BOURRET_FIXED_TOTAL    = 166.71
BOURRET_FIXED_TOTAL_GL = "315001"
BOURRET_FIXED_TOTAL_CC = "EV01"
# (x, y-top measured from the page bottom, width, height) — positioned in the
# blank area below the invoice's totals block, matching where the user marked
# it on their sample invoice so the stamp never covers the freight details.
BOURRET_STAMP_GEOMETRY = (60, 260, 175, 72)

# Les Entreprises Proden always codes to the same AP vendor and cost centre —
# only the GL changes, and it changes the stamp's shape: GL 300009 shows the
# invoice subtotal, GL 300016 shows a "BACKUP" reference (taken from the
# invoice filename) instead.
PRODEN_VENDOR     = "0116000440"
PRODEN_CC         = "ML01"
PRODEN_GL_OPTIONS = ["300009", "300016"]
# Positioned where the user marked it (arrow) on their sample invoice — the
# blank band between the totals block and the notes section.
PRODEN_STAMP_GEOMETRY = (80, 285, 220, 90)

# ─────────────────────────────────────────────────────────────────────────────
# PERSISTENT DATABASE (vendors / GL codes / users)
# ─────────────────────────────────────────────────────────────────────────────
# The tables edited in the Database / Settings modules are stored in
# `database.json` in the GitHub repo. Streamlit Cloud's disk is wiped on every
# restart, so "Save changes" commits the file back to GitHub through the
# Contents API — that way edits survive restarts and redeploys.
#
# Needs these Streamlit secrets (App → Settings → Secrets):
#     [github]
#     token  = "github_pat_..."          # fine-grained PAT, Contents: Read & write
#     repo   = "roc1986/invoice_codification"
#     branch = "main"                    # optional, default "main"
#     path   = "database.json"           # optional, default "database.json"
# Without them the app falls back to the local file (lost on restart).
DB_LOCAL_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "database.json")
DB_KEYS = ("proveedores", "gl_codes", "usuarios")


def _gh_cfg() -> dict | None:
    try:
        cfg = st.secrets.get("github")
    except Exception:
        return None
    if not cfg or not cfg.get("token") or not cfg.get("repo"):
        return None
    return {
        "token":  cfg["token"],
        "repo":   cfg["repo"],
        "branch": cfg.get("branch", "main"),
        "path":   cfg.get("path", "database.json"),
    }


def _gh_url(cfg: dict) -> str:
    return f"https://api.github.com/repos/{cfg['repo']}/contents/{cfg['path']}"


def _gh_headers(cfg: dict) -> dict:
    return {
        "Authorization": f"Bearer {cfg['token']}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }


def _default_db() -> dict:
    return {
        "proveedores": copy.deepcopy(DEFAULT_PROVEEDORES),
        "gl_codes":    copy.deepcopy(DEFAULT_GL_CODES),
        "usuarios":    DEFAULT_USERS.copy(),
    }


@st.cache_data(ttl=300, show_spinner=False)
def _load_db_cached() -> dict:
    """Latest saved DB: GitHub (if configured) → local file → built-in defaults."""
    db = _default_db()
    loaded = None
    cfg = _gh_cfg()
    if cfg:
        try:
            r = requests.get(_gh_url(cfg), headers=_gh_headers(cfg),
                             params={"ref": cfg["branch"]}, timeout=15)
            if r.status_code == 200:
                loaded = json.loads(base64.b64decode(r.json()["content"]).decode("utf-8"))
        except Exception:
            loaded = None
    if loaded is None and os.path.exists(DB_LOCAL_PATH):
        try:
            with open(DB_LOCAL_PATH, encoding="utf-8") as f:
                loaded = json.load(f)
        except Exception:
            loaded = None
    if isinstance(loaded, dict):
        for k in DB_KEYS:
            if isinstance(loaded.get(k), list) and loaded[k]:
                db[k] = loaded[k]
    return db


def load_db() -> dict:
    return copy.deepcopy(_load_db_cached())


def persist_db() -> tuple[bool, str]:
    """
    Save the current vendors / GL codes / users tables permanently.
    Returns (ok, message). Always writes the local file; commits to GitHub
    when the [github] secrets are configured.
    """
    db = {k: st.session_state[k] for k in DB_KEYS}
    payload = json.dumps(db, indent=2, ensure_ascii=False) + "\n"
    # Skip if identical to what this session last saved (avoids repeat commits
    # when an uploader re-triggers the import on every rerun)
    if st.session_state.get("_db_last_persisted") == payload:
        return True, "Already saved."
    try:
        with open(DB_LOCAL_PATH, "w", encoding="utf-8") as f:
            f.write(payload)
    except Exception:
        pass

    cfg = _gh_cfg()
    if not cfg:
        return False, ("GitHub storage is not configured — the change is only kept until "
                       "the app restarts. Add the [github] secrets to make it permanent.")
    try:
        sha = None
        r = requests.get(_gh_url(cfg), headers=_gh_headers(cfg),
                         params={"ref": cfg["branch"]}, timeout=15)
        if r.status_code == 200:
            sha = r.json().get("sha")
        elif r.status_code != 404:
            return False, f"GitHub read failed ({r.status_code}): {r.text[:200]}"
        body = {
            "message": "Update database.json from the app",
            "content": base64.b64encode(payload.encode("utf-8")).decode("ascii"),
            "branch":  cfg["branch"],
        }
        if sha:
            body["sha"] = sha
        r = requests.put(_gh_url(cfg), headers=_gh_headers(cfg), json=body, timeout=20)
        if r.status_code not in (200, 201):
            return False, f"GitHub save failed ({r.status_code}): {r.text[:200]}"
    except Exception as e:
        return False, f"GitHub save failed: {e}"
    st.session_state["_db_last_persisted"] = payload
    _load_db_cached.clear()
    return True, "Saved permanently to GitHub."


def report_persist(ok: bool, msg: str):
    if ok:
        st.toast(f"☁️ {msg}")
    else:
        st.warning(f"⚠️ {msg}")


# ─────────────────────────────────────────────────────────────────────────────
# SESSION STATE INIT
# ─────────────────────────────────────────────────────────────────────────────
def init_state():
    if any(k not in st.session_state for k in DB_KEYS):
        _db = load_db()
        for k in DB_KEYS:
            if k not in st.session_state:
                st.session_state[k] = _db[k]
    defaults = {
        "active_module":       None,
        "processed":           [],
        "stamp_x":             281,
        "stamp_y_top":         594,
        "stamp_w":             230,
        "stamp_h":             82,
        # Matcher state
        "matcher_results":     None,
        "matcher_zip":         None,
        "matcher_upload_key":  0,
        # Splitter state
        "splitter_results":    [],   # [{"filename", "pdf_bytes", "invoice_no", "cc", "bol", "pages", "warning", "ocr_used"}]
        "splitter_zip":        None,
        "splitter_upload_key": 0,
        "splitter_rotation":   0,    # rotation applied to scanned (OCR) batches
        # Bourret splitter state
        "bourret_results":     [],   # [{"filename", "pdf_bytes", "invoice_no", "pod_no", "pages", "warning", "ocr_used"}]
        "bourret_zip":         None,
        "bourret_upload_key":  0,
        "bourret_rotation":    0,
        # AP Audit state
        "audit_results":       None,
        "audit_data_count":    0,
        # Payment Packager state
        "payment_result":          None,
        "payment_batches":         [],   # [{"label", "files": [{"name", "bytes"}]}]
        "payment_batch_form_key":  0,
        # Reconciliation state
        "recon_results":           None,
        "recon_zip":               None,
        "recon_upload_key":        0,
        "recon_statement_total":   None,
        "recon_grand_total":       None,
        "recon_check_po":          True,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()

# ─────────────────────────────────────────────────────────────────────────────
# ── SPLITTER FUNCTIONS ────────────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

def _splitter_get_cc(raw_prefix: str) -> str:
    """
    Map the raw 2-char prefix from Customer Order No. to the CC used in filename.
    Looks up the vendor table: prefijo -> cc field -> take first 2 chars.
    e.g.  ML -> ML01 -> "ML"
          MD -> EV01 -> "EV"
    Falls back to the raw prefix if not found.
    """
    if not raw_prefix:
        return "??"
    key = raw_prefix.upper().strip()
    for row in st.session_state.proveedores:
        if str(row.get("prefijo", "")).upper().strip() == key:
            cc_val = str(row.get("cc", ""))
            return cc_val[:2].upper() if len(cc_val) >= 2 else cc_val.upper()
    return key  # fallback: use raw prefix as-is


def _splitter_extract_invoice_no(lines: list) -> str | None:
    """
    Invoice number appears on the line JUST BEFORE 'INVOICE No/No DE FACTURE'.
    Also handles it trailing on the same line.
    """
    for i, line in enumerate(lines):
        if "INVOICE NO" in line.upper() and "FACTURE" in line.upper():
            # Number at end of same line (allow trailing OCR noise like a
            # stray "-" or "=" picked up from a table border on scanned batches)
            m = re.search(r"(\d{7,10})[^\d]*$", line)
            if m:
                return m.group(1)
            # Number on any of the 4 preceding lines
            for j in range(max(0, i - 4), i):
                m = re.fullmatch(r"\d{6,10}", lines[j].strip())
                if m:
                    return lines[j].strip()
            break
    return None


def _splitter_extract_order_no(lines: list) -> str | None:
    """
    Customer Order No. appears in a line like:
      635108  100  ML11465  Dec 18, 2025  778713917 ...
    Returns the full order number e.g. 'ML11465'.
    """
    for line in lines:
        # \|?\s* tolerates a stray "|" the way OCR sometimes misreads the
        # table's vertical grid line on scanned batches
        m = re.search(r"\d{6}\s+\d{2,3}\s+\|?\s*([A-Za-z]{2}\d{4,7})\b", line, re.IGNORECASE)
        if m:
            return m.group(1).upper()
    return None


def _splitter_extract_bol(lines: list) -> str | None:
    """
    Bill of Lading rules:
    • Two-line BOL — the second line contains the value to use:
        Layout A:  F0002775  1  CAWT25  ...  (line 1)
                   354192  195.331  MSF  4824  LB  ML11465  (line 2 ← USE THIS)
        Layout B:  F0002776  3  PRCM30  ...  (line 1)
                   24286651  606.06  MSF  18120  LB  ML11673  (line 2 ← USE THIS)
        Layout D:  F0003209  10  EPCM22  ...  (line 1)
                   5159  2671.652  MSF  59776  LB  ML11952  (line 2 ← USE THIS)
        Layout E:  F0003255  10  EPCM22  ...  (line 1)
                   M-16221  2384.045  MSF  53887  LB  ML11952  (line 2 ← USE THIS)
      All layouts: line 2 starts with the shipment identifier (3–9 digits,
      optionally prefixed by 1–2 letters and an optional hyphen), then a
      decimal quantity, then MSF.
    • Single-line BOL:
        N0089112  8  LB2035  35# EnviroLiner ...  (alphanumeric ← USE THIS)
    Always use the LAST (second) BOL value when two exist.
    For multi-item invoices, use the BOL from the FIRST item only.
    """
    # Priority: second-line BOL — identifier followed by decimal+MSF
    # The identifier can be:
    #   • Pure digits   : 354192, 24286651  (layouts A & B)
    #   • Letter+digits : C249328           (layout C — letter-prefixed BOL)
    #   • Short digits  : 5159              (layout D — 3-4 digit shipment no.)
    #   • Letter-hyphen : M-16221           (layout E — hyphenated shipment no.)
    # The optional 1-2 letter prefix (with optional hyphen) covers all layouts;
    # the "<decimal> MSF" that follows keeps the match specific to this line.
    for line in lines:
        m = re.match(r"^((?:[A-Za-z]{1,2}-?)?\d{3,9})\s+[\d,]+\.[\d]+\s+MSF\b", line.strip(), re.IGNORECASE)
        if m:
            return m.group(1).upper()

    # Fallback: alphanumeric single-line BOL (e.g. C0012857, N0089112)
    # Product code after qty can be alphabetic (CAWT25) OR numeric (001912) —
    # only require: letter + 5-9 digits, space, qty digits, space
    for line in lines:
        m = re.match(r"^([A-Za-z]\d{5,9})\s+\d+\s", line.strip(), re.IGNORECASE)
        if m:
            return m.group(1).upper()

    return None


def _splitter_render_page_image(pdf_bytes: bytes, page_no: int, dpi: int = 200):
    """Render one 1-based page of a PDF to a PIL image, or None if OCR deps
    are unavailable or rendering fails."""
    if not OCR_AVAILABLE:
        return None
    try:
        images = convert_from_bytes(pdf_bytes, first_page=page_no, last_page=page_no, dpi=dpi)
    except Exception:
        return None
    return images[0] if images else None


def _shrink_split_pdf(pdf_bytes: bytes) -> bytes:
    """
    Shrink a split-out invoice back down to roughly its fair share of the
    original batch's size. Atlantic's batch PDFs embed the FULL (non-
    subsetted) Arial / Arial Bold TrueType programs once (~100 KB each) and
    reuse that same font object on every page; pypdf's per-page extraction
    has to carry a self-contained copy of whatever a retained page actually
    references, so every split invoice re-embeds the whole ~200 KB of font
    data even though its own text only needs a handful of glyphs from it.
    A 13-page, 289 KB batch was observed splitting into ~230 KB files
    instead of ~25 KB ones.

    Two passes, each independently optional:
      1. pikepdf's remove_unreferenced_resources() drops any resource the
         retained page doesn't reference at all (handles batches that
         instead over-share via an inherited /Resources dict).
      2. Ghostscript's pdfwrite device with -dSubsetFonts re-embeds only
         the glyphs actually used — this is what shrinks the Arial/Arial
         Bold case above (confirmed: 226 KB -> 65 KB on a real batch,
         pixel-identical when re-rendered).
    Falls back to the smallest bytes obtained so far when a tool is
    missing or errors out, so this never makes the file bigger or breaks
    on an unusual PDF.
    """
    result = pdf_bytes

    if PIKEPDF_AVAILABLE:
        try:
            with pikepdf.open(BytesIO(result)) as pdf:
                pdf.remove_unreferenced_resources()
                out = BytesIO()
                pdf.save(out)
                result = out.getvalue()
        except Exception:
            pass

    if GHOSTSCRIPT_PATH:
        try:
            with tempfile.TemporaryDirectory() as tmp:
                in_path  = f"{tmp}/in.pdf"
                out_path = f"{tmp}/out.pdf"
                with open(in_path, "wb") as f:
                    f.write(result)
                proc = subprocess.run(
                    [GHOSTSCRIPT_PATH, "-sDEVICE=pdfwrite", "-dCompatibilityLevel=1.4",
                     "-dSubsetFonts=true", "-dCompressFonts=true",
                     "-dNOPAUSE", "-dQUIET", "-dBATCH",
                     f"-sOutputFile={out_path}", in_path],
                    capture_output=True, timeout=60,
                )
                if proc.returncode == 0:
                    with open(out_path, "rb") as f:
                        gs_bytes = f.read()
                    if gs_bytes:
                        result = gs_bytes
        except Exception:
            pass

    return result


def _splitter_suggest_rotation(pdf_bytes: bytes, sample_pages: int = 3) -> int:
    """
    Best-effort guess at the page rotation needed for a scanned batch —
    scanners commonly output pages sideways. Scores each candidate angle
    (90/270 checked before 0/180, since a sideways scan is the far more
    common case) by OCR-ing a few sample pages and rewarding a page whose
    text actually matches the invoice-number pattern; this is only a
    *default* — the UI shows thumbnails of all four candidates so the
    user confirms or overrides it visually before anything is split.
    """
    reader = PdfReader(BytesIO(pdf_bytes))
    n = min(sample_pages, len(reader.pages))
    if n == 0:
        return 0

    scores = {90: 0.0, 270: 0.0, 0: 0.0, 180: 0.0}
    for page_no in range(1, n + 1):
        img = _splitter_render_page_image(pdf_bytes, page_no, dpi=150)
        if img is None:
            continue
        for angle in scores:
            rimg = img.rotate(angle, expand=True) if angle else img
            try:
                text = pytesseract.image_to_string(rimg)
            except Exception:
                text = ""
            lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
            if _splitter_extract_invoice_no(lines):
                scores[angle] += 20
            t = text.upper()
            if "INVOICE" in t:
                scores[angle] += 3
            if "FACTURE" in t:
                scores[angle] += 3
            if "ATLANTIC" in t:
                scores[angle] += 1
    return max(scores, key=scores.get)


def split_batch_pdf(pdf_bytes: bytes, rotation: int = 0, progress_callback=None) -> list:
    """
    Split a multi-invoice Atlantic batch PDF into individual invoices.

    Handles both regular (text-layer) batch PDFs and scanned batches with
    no embedded text — those fall back to OCR automatically. `rotation`
    (0/90/180/270) corrects pages that came out of the scanner sideways:
    it's applied before OCR *and* baked into the output PDFs so the split
    invoices open upright. progress_callback(page_no, total_pages), when
    given, is called for each page while OCR is running (it's slow).

    Returns list of dicts:
      { filename, pdf_bytes, invoice_no, cc, bol, pages (1-based),
        source_pages, page_count, warning, ocr_used }
    """
    reader = PdfReader(BytesIO(pdf_bytes))

    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        page_texts = [p.extract_text() or "" for p in pdf.pages]

    total_pages = len(page_texts)
    needs_ocr = OCR_AVAILABLE and len("".join(page_texts[:3]).strip()) < 30

    if needs_ocr:
        page_texts = []
        for page_idx in range(total_pages):
            if progress_callback:
                progress_callback(page_idx + 1, total_pages)
            img = _splitter_render_page_image(pdf_bytes, page_idx + 1, dpi=200)
            if img is not None and rotation:
                img = img.rotate(rotation, expand=True)
            page_texts.append(pytesseract.image_to_string(img) if img is not None else "")

    invoices = []   # accumulated invoice dicts
    current  = None # {"number", "cc_raw", "bol", "pages": [0-based idx]}

    for page_idx, text in enumerate(page_texts):
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

        is_continuation = (
            "...Continued from previous page" in text
            or "Continued from previous page" in text
        )

        if is_continuation and current is not None:
            current["pages"].append(page_idx)
            continue

        inv_no = _splitter_extract_invoice_no(lines)

        if inv_no:
            if current is not None:
                invoices.append(current)
            order_no = _splitter_extract_order_no(lines)
            cc_raw   = order_no[:2].upper() if order_no else None
            bol      = _splitter_extract_bol(lines)
            current  = {
                "number":  inv_no,
                "cc_raw":  cc_raw,
                "bol":     bol,
                "pages":   [page_idx],
            }
        elif current is not None:
            # Page without a clear invoice marker — attach to current
            current["pages"].append(page_idx)

    if current is not None:
        invoices.append(current)

    # Build output list
    results = []
    for inv in invoices:
        writer = PdfWriter()
        for p in inv["pages"]:
            page = reader.pages[p]
            if needs_ocr and rotation:
                # `rotation` is expressed in PIL's counter-clockwise
                # convention (it's what corrects the OCR preview image);
                # pypdf's Page.rotate() is clockwise, so it needs the
                # opposite angle to land on the same upright orientation.
                page.rotate((-rotation) % 360)
            writer.add_page(page)
        buf = BytesIO()
        writer.write(buf)
        split_bytes = _shrink_split_pdf(buf.getvalue())

        inv_no = inv["number"]
        cc     = _splitter_get_cc(inv["cc_raw"]) if inv["cc_raw"] else "??"
        bol    = inv["bol"] or "??"
        warn   = None
        if inv["cc_raw"] is None:
            warn = "⚠️ Customer Order No. not detected — CC set to '??'"
        if inv["bol"] is None:
            warn = (warn or "") + "  ⚠️ Bill of Lading not detected — BOL set to '??'"
        if needs_ocr:
            warn = (warn or "") + "  📷 Read via OCR — please double-check the fields"

        results.append({
            "filename":     f"{inv_no} {cc} {bol}.pdf",
            "pdf_bytes":    split_bytes,
            "invoice_no":   inv_no,
            "cc":           cc,
            "bol":          bol,
            "source_pages": [p + 1 for p in inv["pages"]],
            "page_count":   len(inv["pages"]),
            "warning":      warn,
            "ocr_used":     needs_ocr,
        })

    return results


def make_splitter_zip(results: list) -> bytes:
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in results:
            zf.writestr(item["filename"], item["pdf_bytes"])
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# ── BOURRET SPLITTER FUNCTIONS ────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

def _bourret_extract_ids(lines: list) -> tuple:
    """
    pdfplumber reads the Bourret voucher's two-column header top-to-bottom,
    which interleaves it with the invoice/POD numbers like this:
        14641637              <- Invoice No. (line right BEFORE the marker)
        TRANSPORT BOURRET INC.
        24-08-2026
        24-08-2026
        JJ-MM-AAAA
        DD-MM-YYYY
        59061392              <- POD No. (first all-digit line AFTER the marker)
        6183                  <- carrier reference code (ignored)
    The marker also reappears later near the remittance address, where the
    preceding line isn't a bare number — so only the first occurrence with
    a valid invoice number actually matches.
    Returns (invoice_no, pod_no) — either may be None if not found.
    """
    for i, line in enumerate(lines):
        if "TRANSPORT BOURRET" in line.upper():
            invoice_no = None
            if i > 0 and re.fullmatch(r"\d{6,10}", lines[i - 1].strip()):
                invoice_no = lines[i - 1].strip()
            if not invoice_no:
                continue
            pod_no = None
            for ln in lines[i + 1:i + 8]:
                if re.fullmatch(r"\d{6,10}", ln.strip()):
                    pod_no = ln.strip()
                    break
            return invoice_no, pod_no
    return None, None


def _bourret_extract_invoice_date(lines: list) -> "date | None":
    """The invoice date is the first DD-MM-YYYY date right after the invoice
    number / 'TRANSPORT BOURRET INC.' marker (see _bourret_extract_ids)."""
    for i, line in enumerate(lines):
        if "TRANSPORT BOURRET" in line.upper():
            if not (i > 0 and re.fullmatch(r"\d{6,10}", lines[i - 1].strip())):
                continue
            for ln in lines[i + 1:i + 4]:
                m = re.fullmatch(r"(\d{2})-(\d{2})-(\d{4})", ln.strip())
                if m:
                    dd, mm, yyyy = (int(g) for g in m.groups())
                    try:
                        return date(yyyy, mm, dd)
                    except ValueError:
                        return None
            break
    return None


def _bourret_extract_total(pdf_bytes: bytes) -> "float | None":
    """Finds the 'Total' row (not 'Sous-total / Sub-total') via word
    positions and reads the amount next to it — Bourret's two-column layout
    interleaves labels and values in a way plain joined text can't reflow."""
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        words = pdf.pages[0].extract_words(x_tolerance=3, y_tolerance=3)
    rows: dict = {}
    for w in words:
        yk = round(w["top"] / 4) * 4
        rows.setdefault(yk, []).append(w)
    for yk in sorted(rows):
        row_ws = sorted(rows[yk], key=lambda w: w["x0"])
        row_tx = " ".join(w["text"] for w in row_ws).upper()
        if "TOTAL" in row_tx and "SOUS" not in row_tx and "SUB" not in row_tx:
            for w in row_ws:
                clean = w["text"].replace(",", "").replace("$", "")
                if re.fullmatch(r"\d+\.\d{2}", clean):
                    return float(clean)
    return None


def _bourret_suggest_rotation(pdf_bytes: bytes, sample_pages: int = 3) -> int:
    """Same idea as _splitter_suggest_rotation, scored against the Bourret
    invoice/POD pattern instead of the Atlantic one."""
    reader = PdfReader(BytesIO(pdf_bytes))
    n = min(sample_pages, len(reader.pages))
    if n == 0:
        return 0

    scores = {90: 0.0, 270: 0.0, 0: 0.0, 180: 0.0}
    for page_no in range(1, n + 1):
        img = _splitter_render_page_image(pdf_bytes, page_no, dpi=150)
        if img is None:
            continue
        for angle in scores:
            rimg = img.rotate(angle, expand=True) if angle else img
            try:
                text = pytesseract.image_to_string(rimg)
            except Exception:
                text = ""
            lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
            invoice_no, pod_no = _bourret_extract_ids(lines)
            if invoice_no and pod_no:
                scores[angle] += 20
            if "TRANSPORT BOURRET" in text.upper():
                scores[angle] += 3
    return max(scores, key=scores.get)


def split_bourret_batch_pdf(pdf_bytes: bytes, rotation: int = 0, progress_callback=None) -> list:
    """
    Split a Transport Bourret AP voucher batch into individual invoices.

    Each invoice starts on a page carrying 'TRANSPORT BOURRET INC.' (the
    invoice page) and is followed by its backup page(s) — proof of
    delivery / scanned bill of lading — up to the next invoice marker.
    Handles both regular (text-layer) batches and scanned batches, which
    fall back to OCR automatically. `rotation` (0/90/180/270) corrects
    pages that came out of the scanner sideways.

    Returns list of dicts:
      { filename, pdf_bytes, invoice_no, pod_no, source_pages, page_count,
        warning, ocr_used }
    """
    reader = PdfReader(BytesIO(pdf_bytes))

    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        page_texts = [p.extract_text() or "" for p in pdf.pages]

    total_pages = len(page_texts)
    needs_ocr = OCR_AVAILABLE and len("".join(page_texts[:3]).strip()) < 30

    if needs_ocr:
        page_texts = []
        for page_idx in range(total_pages):
            if progress_callback:
                progress_callback(page_idx + 1, total_pages)
            img = _splitter_render_page_image(pdf_bytes, page_idx + 1, dpi=200)
            if img is not None and rotation:
                img = img.rotate(rotation, expand=True)
            page_texts.append(pytesseract.image_to_string(img) if img is not None else "")

    invoices = []   # accumulated invoice dicts
    current  = None  # {"invoice_no", "pod_no", "pages": [0-based idx]}

    for page_idx, text in enumerate(page_texts):
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        invoice_no, pod_no = _bourret_extract_ids(lines)

        if invoice_no:
            if current is not None:
                invoices.append(current)
            current = {"invoice_no": invoice_no, "pod_no": pod_no, "pages": [page_idx]}
        elif current is not None:
            current["pages"].append(page_idx)

    if current is not None:
        invoices.append(current)

    results = []
    for inv in invoices:
        writer = PdfWriter()
        for p in inv["pages"]:
            page = reader.pages[p]
            if needs_ocr and rotation:
                # Same convention as the Atlantic splitter: PIL rotates
                # counter-clockwise, pypdf's Page.rotate() clockwise.
                page.rotate((-rotation) % 360)
            writer.add_page(page)
        buf = BytesIO()
        writer.write(buf)
        split_bytes = _shrink_split_pdf(buf.getvalue())

        invoice_no = inv["invoice_no"]
        pod_no     = inv["pod_no"] or "??"
        warn = None
        if inv["pod_no"] is None:
            warn = "⚠️ POD number not detected — set to '??'"
        if needs_ocr:
            warn = (warn or "") + "  📷 Read via OCR — please double-check the fields"

        results.append({
            "filename":     f"{invoice_no} EV {pod_no}.pdf",
            "pdf_bytes":    split_bytes,
            "invoice_no":   invoice_no,
            "pod_no":       pod_no,
            "source_pages": [p + 1 for p in inv["pages"]],
            "page_count":   len(inv["pages"]),
            "warning":      warn,
            "ocr_used":     needs_ocr,
        })

    return results


def make_bourret_zip(results: list) -> bytes:
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in results:
            zf.writestr(item["filename"], item["pdf_bytes"])
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# ── CODIFIER FUNCTIONS ────────────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

def get_vendor_cc(prefix: str):
    prefix = prefix.upper()
    for row in st.session_state.proveedores:
        if str(row["prefijo"]).upper() == prefix:
            return str(row["vendor"]), str(row["cc"])
    return None, None


def get_gl(product_code: str) -> str | None:
    if not product_code:
        return None
    code = product_code.upper().strip()
    for row in st.session_state.gl_codes:
        if str(row["codigo"]).upper().strip() == code:
            return str(row["gl"])
    return None


def extract_invoice_data(pdf_bytes: bytes, filename: str = "") -> dict:
    result = {
        "invoice_no": None, "customer_order": None, "cc_prefix": None,
        "product_code": None, "is_six": False, "raw_lines": [],
        "ocr_used": False, "error": None,
    }
    try:
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            if not pdf.pages:
                result["error"] = "Empty PDF"
                return result
            text = pdf.pages[0].extract_text() or ""

        if len(text.strip()) < 50:
            if OCR_AVAILABLE:
                try:
                    images = convert_from_bytes(pdf_bytes, first_page=1, last_page=1, dpi=200)
                    text = pytesseract.image_to_string(images[0])
                    result["ocr_used"] = True
                except Exception as ocr_err:
                    result["error"] = f"OCR failed: {ocr_err}"
                    return result
            else:
                result["error"] = "Scanned PDF — OCR not available"
                return result

        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        result["raw_lines"] = lines
        text_upper = text.upper()

        for i, line in enumerate(lines):
            if "INVOICE NO" in line.upper() and "FACTURE" in line.upper():
                m = re.search(r"(\d{7,10})\s*$", line)
                if m:
                    result["invoice_no"] = m.group(1)
                    result["is_six"] = result["invoice_no"].startswith("6")
                    break
                for j in range(max(0, i - 5), i):
                    if re.fullmatch(r"\d{6,10}", lines[j]):
                        result["invoice_no"] = lines[j]
                        result["is_six"] = result["invoice_no"].startswith("6")
                        break
                break

        if not result["invoice_no"] and filename:
            m = re.match(r"(\d{6,10})", filename)
            if m:
                result["invoice_no"] = m.group(1)
                result["is_six"] = result["invoice_no"].startswith("6")

        for line in lines:
            m = re.search(r"\d{6}\s+\d{2,3}\s+\|?\s*([A-Za-z]{2}\d{4,7})\b", line, re.IGNORECASE)
            if m:
                result["customer_order"] = m.group(1).upper()
                result["cc_prefix"] = m.group(1)[:2].upper()
                break

        known_codes = sorted(
            [str(r["codigo"]).upper() for r in st.session_state.gl_codes],
            key=len, reverse=True,
        )
        for code in known_codes:
            if re.search(r"\b" + re.escape(code) + r"\b", text_upper):
                result["product_code"] = code
                break

    except Exception as e:
        result["error"] = str(e)

    return result


def create_stamp(user, vendor, cc, gl, coding_date, page_w, page_h, rotation=0,
                  geometry=None, lines_override=None, box=True,
                  text_color=(0.85, 0.0, 0.0)):
    """
    geometry, when given, overrides the globally-configured stamp position/size
    (st.session_state.stamp_*, set in Settings) with an explicit
    (x, y_top_from_bottom, width, height) tuple — used for invoice formats
    whose safe stamping area differs from Atlantic's own invoices, such as
    Transport Bourret's or Proden's.

    lines_override, when given, replaces the default 4-line POSTED BY / VENDOR
    / CC+GL / DATE layout with an arbitrary list of lines — used by formats
    whose stamp content varies by more than just these four fields, such as
    Proden's GL-dependent AMOUNT/BACKUP line.

    box=False skips the bordered/filled rectangle and draws text_color text
    directly at `geometry` instead — used for the voucher reference, which
    goes next to the coding stamp as plain text rather than its own box
    (matching how it used to be handwritten there).
    """
    if geometry:
        sx, sy_top, sw, sh = geometry
    else:
        sx     = st.session_state.stamp_x
        sy_top = st.session_state.stamp_y_top
        sw     = st.session_state.stamp_w
        sh     = st.session_state.stamp_h
    margin = 18
    if lines_override is not None:
        stamp_lines = lines_override
    else:
        date_str = (coding_date.strftime("%d/%m/%Y")
                    if hasattr(coding_date, "strftime") else str(coding_date))
        stamp_lines = [
            f"POSTED BY: {user}",
            f"VENDOR: {vendor}",
            f"CC: {cc}  |  GL: {gl}",
            f"DATE: {date_str}",
        ]
    packet = BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_w, page_h))
    if rotation in (90, 270):
        disp_w, disp_h = page_h, page_w
        disp_cx = disp_w / 2
        disp_cy = disp_h - margin - sh / 2
        if rotation == 90:
            cx_pdf, cy_pdf = page_w - disp_cy, disp_cx
            rot_angle = 90
        else:
            cx_pdf, cy_pdf = disp_cy, page_w - disp_cx
            rot_angle = 90
        c.saveState()
        c.translate(cx_pdf, cy_pdf)
        c.rotate(rot_angle)
        lx, ly = -sw / 2, -sh / 2
        if box:
            c.setStrokeColorRGB(0.85, 0.0, 0.0)
            c.setFillColorRGB(1.0, 1.0, 1.0)
            c.setLineWidth(1.8)
            c.rect(lx, ly, sw, sh, fill=1)
        c.setFillColorRGB(*text_color)
        c.setFont("Helvetica-Bold", 8.5)
        line_h = sh / (len(stamp_lines) + 1.2)
        tx, ty = lx + 10, ly + sh - line_h
        for i, line in enumerate(stamp_lines):
            c.drawString(tx, ty - i * line_h, line)
        c.restoreState()
    else:
        sy_bot = sy_top - sh
        if box:
            c.setStrokeColorRGB(0.85, 0.0, 0.0)
            c.setFillColorRGB(1.0, 1.0, 1.0)
            c.setLineWidth(1.8)
            c.rect(sx, sy_bot, sw, sh, fill=1)
        c.setFillColorRGB(*text_color)
        c.setFont("Helvetica-Bold", 8.5)
        line_h = sh / (len(stamp_lines) + 1.2)
        tx, ty = sx + 10, sy_bot + sh - line_h
        for i, line in enumerate(stamp_lines):
            c.drawString(tx, ty - i * line_h, line)
    c.save()
    packet.seek(0)
    return packet.read()


def stamp_pdf(original_bytes, stamp_bytes):
    reader = PdfReader(BytesIO(original_bytes))
    stamp_reader = PdfReader(BytesIO(stamp_bytes))
    stamp_page = stamp_reader.pages[0]
    # Pages must belong to the writer before they're modified: pypdf 7
    # refuses merge_page() on a page still owned by the reader.
    writer = PdfWriter(clone_from=reader)
    writer.pages[0].merge_page(stamp_page)
    out = BytesIO()
    writer.write(out)
    out.seek(0)
    return out.read()


def process_one(original_bytes, user, vendor, cc, gl, coding_date, geometry=None, lines_override=None):
    reader = PdfReader(BytesIO(original_bytes))
    page = reader.pages[0]
    pw = float(page.mediabox.width)
    ph = float(page.mediabox.height)
    rotation = int(page.get("/Rotate", 0) or 0)
    stamp_bytes = create_stamp(user, vendor, cc, gl, coding_date, pw, ph, rotation,
                                geometry=geometry, lines_override=lines_override)
    return stamp_pdf(original_bytes, stamp_bytes)


def _already_coded(pdf_bytes: bytes) -> bool:
    """
    True if page 1 already carries a coding stamp ('POSTED BY:', common to
    every stamp format/module). Re-stamping a file that's already coded
    draws a new stamp box directly on top of the old one without removing
    its underlying text — the box only visually covers it, so both sets of
    text remain in the PDF, spatially overlapping closely enough that text
    extraction (e.g. the AP Audit reading a stamp back) can interleave them
    character-by-character into garbage. Checked so Bourret/Proden Coding
    can skip a file instead of corrupting it this way.
    """
    try:
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            text = pdf.pages[0].extract_text() or ""
    except Exception:
        return False
    return "POSTED BY:" in text


def _coding_geometry_for_kind(kind: str) -> tuple:
    """The (x, y_top, w, h) box geometry create_stamp used for this
    invoice's original coding stamp, by supplier — needed to anchor the
    voucher reference text next to it."""
    if kind == "bourret":
        return BOURRET_STAMP_GEOMETRY
    if kind == "proden":
        return PRODEN_STAMP_GEOMETRY
    return (st.session_state.stamp_x, st.session_state.stamp_y_top,
            st.session_state.stamp_w, st.session_state.stamp_h)


def _already_has_folio(pdf_bytes: bytes) -> bool:
    """True if page 1 already carries a voucher reference — 'VOUCHER: <session>-<n>'
    or the older 'FOLIO: …' wording — so re-running voucher assignment
    doesn't stamp the same invoice twice."""
    try:
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            text = pdf.pages[0].extract_text() or ""
    except Exception:
        return False
    upper = text.upper()
    # The stamp prints "VOUCHER:" on its own line (number below it), and the
    # text extractor can interleave that with the coding-stamp lines, so
    # look for the label as a line by itself (or followed by the number).
    return ("FOLIO:" in upper
            or re.search(r"(?m)^\s*VOUCHER:\s*(\d+-\d+)?\s*$", upper) is not None)


def apply_folio_stamp(pdf_bytes: bytes, folio: str, kind: str = "atlantic") -> bytes:
    """
    Writes the assigned voucher (e.g. "26103011-67" = session + voucher no., from
    the A/P Voucher Audit Listing) as plain black text right next to the
    existing red coding-stamp box — the same spot it used to be handwritten,
    now automated by the Invoice Summary & Voucher module.
    """
    sx, sy_top, sw, sh = _coding_geometry_for_kind(kind)
    # Two lines ("VOUCHER:" / number) keep it narrow enough not to run into
    # table lines next to the stamp (e.g. Bourret's weight column).
    folio_geometry = (sx + sw + 8, sy_top, 150, 34)
    reader = PdfReader(BytesIO(pdf_bytes))
    page = reader.pages[0]
    pw = float(page.mediabox.width)
    ph = float(page.mediabox.height)
    rotation = int(page.get("/Rotate", 0) or 0)
    stamp_bytes = create_stamp(
        None, None, None, None, None, pw, ph, rotation,
        geometry=folio_geometry, lines_override=["VOUCHER:", folio],
        box=False, text_color=(0.0, 0.0, 0.0),
    )
    return stamp_pdf(pdf_bytes, stamp_bytes)


# ─────────────────────────────────────────────────────────────────────────────
# ── PRODEN CODING FUNCTIONS ───────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

def _ocr_page1_best(pdf_bytes: bytes, dpis=(200, 300, 150)) -> str:
    """
    OCR page 1, trying a few DPIs and keeping the longest result. Tesseract's
    automatic layout analysis can, for a bordered-table region, silently
    drop a row or two at one DPI while reading it fine at another — observed
    on a real invoice where the "# Facture" / "Date" table rows vanished at
    200 dpi specifically but came through fine at both 150 and 300 dpi.
    Trying a few candidates and keeping the longest recovers from this
    instead of silently losing a field (and, downstream, failing to match
    the invoice in the AP Audit at all).
    """
    if not OCR_AVAILABLE:
        return ""
    best = ""
    for dpi in dpis:
        img = _splitter_render_page_image(pdf_bytes, 1, dpi=dpi)
        if img is None:
            continue
        candidate = pytesseract.image_to_string(img)
        if len(candidate.strip()) > len(best.strip()):
            best = candidate
    return best


def _proden_get_text(pdf_bytes: bytes) -> tuple:
    """
    Page-1 text for a Proden invoice, falling back to OCR when the text
    layer is empty. Some Proden invoices are exported with their body drawn
    as vector outlines instead of real embedded text (no font at all), so
    pdfplumber's extract_text() finds nothing even though the page is fully
    legible. Returns (text, ocr_used).
    """
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        text = pdf.pages[0].extract_text() or ""
    if text.strip():
        return text, False
    ocr_text = _ocr_page1_best(pdf_bytes)
    return ocr_text, bool(ocr_text)


def _proden_extract_subtotal(pdf_bytes: bytes) -> tuple:
    """The 'Sous total' (subtotal before taxes) always appears as
    'Sous total <amount>' on one line once the page's text is joined.
    Returns (amount, ocr_used); amount is None if not found."""
    text, ocr_used = _proden_get_text(pdf_bytes)
    m = re.search(r"Sous\s+total\s+([\d,]+\.\d{2})", text, re.IGNORECASE)
    if not m:
        return None, ocr_used
    return float(m.group(1).replace(",", "")), ocr_used


def _proden_parse_fields_from_text(text: str) -> dict:
    """Pure regex extraction of invoice number / date / total from a Proden
    invoice's page-1 text — split out from _proden_extract_invoice_fields so
    the AP Audit can reuse text it already fetched (possibly via OCR)
    instead of re-reading the PDF."""
    result = {"invoice_no": None, "invoice_date": None, "total": None}

    # A misread colon can OCR as a spurious leading digit (e.g. "# Facture
    # :305919" -> "# Facture 1305919"), so take the LAST 6 digits of
    # whatever run follows "Facture" rather than the first N — Proden's
    # invoice numbers are consistently 6 digits, and a well-formed match
    # (colon read correctly, digits on their own) is already exactly 6, so
    # this is a no-op there.
    m = re.search(r"#\s*Facture\s*:?\s*(\d{4,10})", text, re.IGNORECASE)
    if m:
        digits = m.group(1)
        result["invoice_no"] = digits[-6:] if len(digits) > 6 else digits

    # Colon made optional here too, for the same OCR-dropped-colon reason.
    m = re.search(r"Date\s*:?\s*(\d{4})\.(\d{2})\.(\d{2})", text)
    if m:
        y, mo, d = (int(g) for g in m.groups())
        try:
            result["invoice_date"] = date(y, mo, d)
        except ValueError:
            pass

    m = re.search(r"Total\s+CAD\s+([\d,]+\.\d{2})", text, re.IGNORECASE)
    if m:
        result["total"] = float(m.group(1).replace(",", ""))

    return result


def _proden_extract_invoice_fields(pdf_bytes: bytes) -> dict:
    """Single-pass extraction of everything the AP Audit needs from a Proden
    invoice: invoice number, invoice date, and grand total."""
    text, ocr_used = _proden_get_text(pdf_bytes)
    result = _proden_parse_fields_from_text(text)
    result["ocr_used"] = ocr_used
    return result


def _proden_extract_backup_code(filename: str) -> "str | None":
    """
    The backup reference (needed only for GL 300016) is encoded in the
    filename itself, after the invoice/order numbers, e.g.:
        308824_MLQD84975 - MLIN1532994.pdf  ->  "MLIN1532994"
        308883_MLQD86143.pdf                ->  None (no backup)
    """
    stem = re.sub(r"\.pdf$", "", filename, flags=re.IGNORECASE)
    if " - " in stem:
        return stem.split(" - ", 1)[1].strip()
    return None


def _proden_fiscal_period(coding_date) -> str:
    """Proden's accounting period follows a fiscal year starting in June:
    June=01, July=02, August=03, September=04, ... May=12."""
    return f"{((coding_date.month - 6) % 12) + 1:02d}"


def make_zip(items):
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in items:
            zf.writestr(item["filename"], item["pdf_bytes"])
    buf.seek(0)
    return buf.read()


def _get_processed_zip() -> bytes:
    items = st.session_state.processed
    if not items:
        return b""
    sig = tuple(item["filename"] for item in items)
    if st.session_state.get("_proc_zip_sig") == sig and st.session_state.get("_proc_zip"):
        return st.session_state["_proc_zip"]
    z = make_zip(items)
    st.session_state["_proc_zip"]     = z
    st.session_state["_proc_zip_sig"] = sig
    return z


# ─────────────────────────────────────────────────────────────────────────────
# ── INVOICE MATCHER FUNCTIONS ─────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

def extract_po_from_invoice_name(filename: str) -> str | None:
    """
    Invoice filename format: '{invoice_no} {cost_center} {PO_number}.pdf'
    e.g. '82196530 ML V0020978.pdf'  →  'V0020978'
    """
    name = re.sub(r'\.pdf$', '', filename, flags=re.IGNORECASE).strip()
    parts = name.split(' ')
    if len(parts) >= 3:
        return parts[2].strip()
    return None


def flatten_pdf(pdf_bytes: bytes) -> bytes:
    if PIKEPDF_AVAILABLE:
        try:
            inp = BytesIO(pdf_bytes)
            out = BytesIO()
            with pikepdf.open(inp, suppress_warnings=True) as pdf:
                pdf.save(out)
            out.seek(0)
            return out.read()
        except Exception:
            pass

    if OCR_AVAILABLE:
        try:
            from pdf2image import convert_from_bytes
            pages = convert_from_bytes(pdf_bytes, dpi=120)
            out = BytesIO()
            if len(pages) == 1:
                pages[0].save(out, format="PDF")
            else:
                pages[0].save(out, format="PDF", save_all=True,
                              append_images=pages[1:])
            out.seek(0)
            return out.read()
        except Exception:
            pass

    return pdf_bytes


def merge_two_pdfs(bytes1: bytes, bytes2: bytes) -> bytes:
    if PIKEPDF_AVAILABLE:
        out = BytesIO()
        with pikepdf.Pdf.new() as merged:
            with pikepdf.open(BytesIO(bytes1), suppress_warnings=True) as p1:
                merged.pages.extend(p1.pages)
            with pikepdf.open(BytesIO(bytes2), suppress_warnings=True) as p2:
                merged.pages.extend(p2.pages)
            merged.save(out)
        out.seek(0)
        return out.read()
    else:
        writer = PdfWriter()
        for b in (bytes1, bytes2):
            reader = PdfReader(BytesIO(b))
            for page in reader.pages:
                writer.add_page(page)
        out = BytesIO()
        writer.write(out)
        out.seek(0)
        return out.read()


def _po_aliases(po_file_key: str) -> list:
    """
    Every identifier a PO/backup filename answers to. The full name always
    counts; names with spaces or "_" also answer to each part on its own:
      '5249 M-16300' -> ['5249 M-16300', '5249', 'M-16300']
      '5249_M-16300' -> ['5249_M-16300', '5249', 'M-16300']
    Hyphens are NOT separators — they belong to numbers like M-16300.
    """
    key = po_file_key.strip().upper()
    aliases = [key]
    for part in re.split(r"[\s_]+", key):
        part = part.strip()
        if part and part not in aliases:
            aliases.append(part)
    return aliases


def _po_norm(key: str) -> str:
    """Loose form for comparison: drop spaces/hyphens so 'M-16300' == 'M16300'."""
    return re.sub(r"[\s\-]", "", key.upper())


def run_matching(invoice_files: list, po_files: list,
                 progress_callback=None) -> dict:
    """
    Streams matched/pending PDFs straight into the result ZIP instead of
    holding a second copy of every merged PDF in a Python list — a batch of
    real scanned invoices can otherwise double its peak memory footprint,
    which is enough to hit Render/Streamlit free-tier RAM limits.

    PO bytes are read lazily, only for POs an invoice actually matches —
    eagerly reading every uploaded PO up front duplicated their bytes a
    second time (on top of what Streamlit already buffers per upload) even
    for POs that end up unused.
    """
    # A PO/backup file can carry several shipment identifiers in its name,
    # separated by spaces or "_" — e.g. "5249 M-16300.pdf" is the backup for seal no. 5249
    # AND trailer/BOL no. M-16300. The vendor decides which one prints on the
    # invoice, so every alias is registered and points at the same file.
    po_lookup = {}       # alias key -> (file key, file)
    po_files_by_key = {} # file key  -> file
    for f in po_files:
        file_key = re.sub(r'\.pdf$', '', f.name, flags=re.IGNORECASE).strip().upper()
        po_files_by_key[file_key] = f
    # Registration order = priority on collisions: full filenames first,
    # then the per-number aliases, then the loose (no hyphen/space) forms.
    for file_key, f in po_files_by_key.items():
        po_lookup.setdefault(file_key, (file_key, f))
    for file_key, f in po_files_by_key.items():
        for alias in _po_aliases(file_key)[1:]:
            po_lookup.setdefault(alias, (file_key, f))
    for file_key, f in po_files_by_key.items():
        for alias in _po_aliases(file_key):
            po_lookup.setdefault(_po_norm(alias), (file_key, f))

    used_po_keys = set()
    matched = []
    pending = []
    total = len(invoice_files)

    zip_buf = BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, inv_file in enumerate(invoice_files):
            inv_bytes = inv_file.read()
            fname = inv_file.name

            if progress_callback:
                progress_callback(i, total, fname)

            po_id = extract_po_from_invoice_name(fname)

            if po_id is None:
                zf.writestr(f"pending/{fname}", inv_bytes)
                pending.append({
                    "invoice_name": fname,
                    "po_id":        "—",
                    "reason":       "Invalid filename format (needs at least 3 space-separated parts)",
                })
                continue

            po_key = po_id.upper()
            hit = po_lookup.get(po_key) or po_lookup.get(_po_norm(po_key))
            if hit:
                file_key, po_file = hit
                po_bytes = po_file.getvalue()
                used_po_keys.add(file_key)
                flat_inv = flatten_pdf(inv_bytes)
                flat_po  = flatten_pdf(po_bytes)
                merged   = merge_two_pdfs(flat_inv, flat_po)
                zf.writestr(f"matched/{fname}", merged)
                matched.append({
                    "invoice_name": fname,
                    "po_name":      po_file.name,
                    "po_id":        po_id,
                })
            else:
                zf.writestr(f"pending/{fname}", inv_bytes)
                pending.append({
                    "invoice_name": fname,
                    "po_id":        po_id,
                    "reason":       f"No PO file found for '{po_id}'",
                })

    unmatched_po = [
        key for key in po_files_by_key
        if key not in used_po_keys
    ]

    zip_buf.seek(0)
    return {
        "matched":       matched,
        "pending":       pending,
        "unmatched_po":  unmatched_po,
        "zip_bytes":     zip_buf.read(),
    }


# ─────────────────────────────────────────────────────────────────────────────
# ── COURU CODE FUNCTIONS ──────────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

def extract_couru_data(pdf_bytes: bytes, filename: str = "") -> dict:
    result = {
        "invoice_no": None, "date": None,
        "gl": None, "cc": None, "subtotal": None, "error": None,
    }
    try:
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            if not pdf.pages:
                result["error"] = "Empty PDF"
                return result
            full_text = ""
            for page in pdf.pages:
                full_text += (page.extract_text() or "") + "\n"
            text_upper = full_text.upper()
            lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]

            # Invoice number
            for i, line in enumerate(lines):
                if "INVOICE NO" in line.upper() and "FACTURE" in line.upper():
                    m = re.search(r"(\d{7,10})\s*$", line)
                    if m:
                        result["invoice_no"] = m.group(1)
                        break
                    for j in range(max(0, i - 5), i):
                        if re.fullmatch(r"\d{6,10}", lines[j]):
                            result["invoice_no"] = lines[j]
                            break
                    break
            if not result["invoice_no"] and filename:
                m = re.match(r"(\d{6,10})", filename)
                if m:
                    result["invoice_no"] = m.group(1)

            # Invoice date — last date on the customer-order header line
            date_pat = r'(\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+\d{4})'
            for line in lines:
                if re.search(r'\d{6}\s+\d{2,3}\s+[A-Za-z]{2}\d+', line, re.IGNORECASE):
                    dates = re.findall(date_pat, line, re.IGNORECASE)
                    if dates:
                        result["date"] = dates[-1]
                        break
            if not result["date"]:
                m = re.search(date_pat, full_text, re.IGNORECASE)
                if m:
                    result["date"] = m.group(1)

            # CC from customer order prefix
            for line in lines:
                m = re.search(r"\d{6}\s+\d{2,3}\s+\|?\s*([A-Za-z]{2}\d{4,7})\b", line, re.IGNORECASE)
                if m:
                    _, cc = get_vendor_cc(m.group(1)[:2].upper())
                    result["cc"] = cc
                    break

            # GL from product codes
            known_codes = sorted(
                [str(r["codigo"]).upper() for r in st.session_state.gl_codes],
                key=len, reverse=True,
            )
            if known_codes:
                _pat = r"\b(?:" + "|".join(re.escape(c) for c in known_codes) + r")\b"
                _m = re.search(_pat, text_upper)
                if _m:
                    result["gl"] = get_gl(_m.group(0))

            # Subtotal (total before taxes) — find amount near "Sub Total" label
            for i, line in enumerate(lines):
                if re.search(r'\bsub\s*total\b', line, re.IGNORECASE):
                    amounts = re.findall(r'[\d,]+\.\d{2}', line)
                    if amounts:
                        result["subtotal"] = amounts[0].replace(",", "")
                        break
                    for j in range(max(0, i - 4), i):
                        amounts = re.findall(r'^([\d,]+\.\d{2})$', lines[j])
                        if amounts:
                            result["subtotal"] = amounts[0].replace(",", "")
                            break
                    if result["subtotal"]:
                        break
                    for j in range(i + 1, min(len(lines), i + 3)):
                        amounts = re.findall(r'([\d,]+\.\d{2})', lines[j])
                        if amounts:
                            result["subtotal"] = amounts[0].replace(",", "")
                            break
                    break

    except Exception as e:
        result["error"] = str(e)
    return result


# ─────────────────────────────────────────────────────────────────────────────
# ── AP AUDIT VALIDATION FUNCTIONS ─────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

def _parse_date_str(s: str) -> "date | None":
    """Parse a date string in multiple formats → date object."""
    if not s:
        return None
    s = s.strip()
    for fmt in (
        "%d %b %Y", "%d %B %Y",
        "%d-%b-%Y", "%d-%B-%Y",
        "%d-%b-%y", "%d-%B-%y",
        "%d/%m/%Y", "%m/%d/%Y",
        "%d/%m/%y", "%m/%d/%y",
        "%Y-%m-%d", "%Y/%m/%d",
        "%d.%m.%Y",
    ):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def calc_due_date(invoice_date) -> "date | None":
    """
    Quincena rule: invoice_date + 60 days → round UP to the 15th or 30th.
    The second quincena is always the 30th (never 31).
    """
    if isinstance(invoice_date, str):
        invoice_date = _parse_date_str(invoice_date)
    if not invoice_date:
        return None
    base = invoice_date + timedelta(days=60)
    if base.day <= 15:
        return date(base.year, base.month, 15)
    return date(base.year, base.month, 30)


def _bourret_due_date(invoice_date) -> "date | None":
    """
    Bourret's payment terms are configured in its own vendor profile inside
    the accounting system (not chosen per invoice, unlike Atlantic's
    quincena rule above) and always resolve to the 15th of the calendar
    month right after the invoice date — confirmed against a real posted
    A/P Voucher Audit Listing (8 distinct invoice dates across 2 months,
    100% match).
    """
    if invoice_date is None:
        return None
    y, m = invoice_date.year, invoice_date.month + 1
    if m > 12:
        y, m = y + 1, 1
    return date(y, m, 15)


def _proden_due_date(invoice_date) -> "date | None":
    """Proden's vendor profile uses a plain Net-30 term — due date is
    exactly 30 calendar days after the invoice date, no rounding. Confirmed
    against a real posted A/P Voucher Audit Listing (4 invoices, 100% match)
    — unlike Bourret, whose own profile rounds up to the 15th instead."""
    if invoice_date is None:
        return None
    return invoice_date + timedelta(days=30)


def extract_invoice_date(pdf_bytes: bytes) -> "date | None":
    """
    Extract the INVOICE DATE from an Atlantic invoice PDF.
    Tries: 1) 'INVOICE DATE' label search  2) last date on the customer-order line.
    """
    date_pat = r'(\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+\d{4})'
    try:
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            full_text = ""
            for page in pdf.pages:
                full_text += (page.extract_text() or "") + "\n"
            lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]

            # Method 1: find 'INVOICE DATE' label and grab the adjacent date
            for i, line in enumerate(lines):
                if re.search(r'INVOICE\s+DATE', line, re.IGNORECASE):
                    window = " ".join(lines[i:min(i + 3, len(lines))])
                    m = re.search(date_pat, window, re.IGNORECASE)
                    if m:
                        return _parse_date_str(m.group(1))

            # Method 2: last date on the customer-order header line
            for line in lines:
                if re.search(r'\d{6}\s+\d{2,3}\s+[A-Za-z]{2}\d+', line, re.IGNORECASE):
                    dates = re.findall(date_pat, line, re.IGNORECASE)
                    if dates:
                        return _parse_date_str(dates[-1])
    except Exception:
        pass
    return None


def parse_audit_report(pdf_bytes: bytes) -> tuple:
    """
    Parse the A/P Voucher Audit Listing PDF (Crystal Reports format).

    All pages are merged into a single coordinate space (y-offset per page)
    so invoice blocks that span a page boundary are handled correctly.
    Each block runs from [APINV_y, next_APINV_y) — no cross-invoice contamination.
    Invoice date = date on the same line as the APINV/invoice-number row;
    due date = the next date found in the rows below it (yk+6..yk+45).
    Total is located by the 'Total:' label; falls back to max amount in block.

    Returns (records, session_no) — session_no is the report's "(Session:
    26103011)" header value (a string, e.g. "26103011"), used elsewhere to
    build a voucher's full voucher reference ("<session>-<voucher>"); None if not found.
    """
    records = {}
    session_no = None
    known_ccs = {r["cc"].upper() for r in st.session_state.proveedores}

    _ISO_PAT    = re.compile(r'^\d{4}-\d{2}-\d{2}$')
    _OTHER_PATS = [
        re.compile(r'^\d{1,2}-(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-\d{2,4}$', re.I),
        re.compile(r'^\d{2}/\d{2}/\d{4}$'),
        re.compile(r'^\d{4}/\d{2}/\d{2}$'),
        re.compile(r'^\d{2}\.\d{2}\.\d{4}$'),
    ]
    # Non-anchored versions for searching inside a reconstructed character run
    _DATE_SEARCH_PATS = [
        re.compile(r'\d{4}-\d{2}-\d{2}'),
        re.compile(r'\d{1,2}-(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-\d{2,4}', re.I),
        re.compile(r'\d{2}/\d{2}/\d{4}'),
        re.compile(r'\d{4}/\d{2}/\d{2}'),
        re.compile(r'\d{2}\.\d{2}\.\d{4}'),
    ]

    def _is_date_word(text: str) -> "date | None":
        t = text.strip()
        if _ISO_PAT.match(t):
            return _parse_date_str(t)
        for p in _OTHER_PATS:
            if p.match(t):
                return _parse_date_str(t)
        return None

    def _row_date(ys: list) -> "date | None":
        """First date word found scanning the given rows top-to-bottom."""
        for y in ys:
            for w in sorted(row_map.get(y, []), key=lambda w: w["x0"]):
                d = _is_date_word(w["text"])
                if d:
                    return d
        return None

    def _chars_date(top_lo: float, top_hi: float, x_lo, x_hi) -> "date | None":
        """
        Read a date directly from the character stream within a y/x box.

        Crystal Reports can overflow a long Party name into the date
        column's x-range; both text runs then share the same x0 per
        character cell, and pdfplumber's word merge garbles them into one
        string (e.g. "0M2L6-08-12" instead of "2026-08-12"). Rebuilding
        the cell from characters and picking, at each x0, the glyph most
        likely to be a genuine date character (digit > separator > other)
        recovers the real date even when the overflow text itself
        contains a hyphen at that same position.
        """
        if x_lo is None or x_hi is None:
            return None
        cell = [c for c in all_chars
                if top_lo <= c["top"] <= top_hi and x_lo - 5 <= c["x0"] < x_hi]
        if not cell:
            return None

        def _priority(t: str) -> int:
            if t.isdigit():
                return 2
            if t in "-/.":
                return 1
            return 0

        by_x = {}
        for c in cell:
            x0 = round(c["x0"], 1)
            t = c["text"]
            pr = _priority(t)
            prev = by_x.get(x0)
            if prev is None or pr > prev[1]:
                by_x[x0] = (t, pr)
        s = "".join(v[0] for _, v in sorted(by_x.items()))
        for p in _DATE_SEARCH_PATS:
            m = p.search(s)
            if m:
                return _parse_date_str(m.group(0))
        return None

    try:
        # ── Merge all pages into one coordinate space ────────────────────────────
        all_words: list = []
        all_chars: list = []
        y_offset = 0.0
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            if pdf.pages:
                m_session = re.search(r'Session:\s*(\d+)', pdf.pages[0].extract_text() or "",
                                       re.IGNORECASE)
                if m_session:
                    session_no = m_session.group(1)
            for page in pdf.pages:
                pw = page.extract_words(
                    x_tolerance=3, y_tolerance=3,
                    keep_blank_chars=False, use_text_flow=False,
                )
                for w in pw:
                    nw = dict(w)
                    nw["top"]    = w["top"]    + y_offset
                    nw["bottom"] = w["bottom"] + y_offset
                    all_words.append(nw)
                for ch in page.chars:
                    nc = dict(ch)
                    nc["top"] = ch["top"] + y_offset
                    all_chars.append(nc)
                y_offset += page.height

        if not all_words:
            return records, session_no

        # Date column x-range, from the "Invoice Date / Due Date" header
        # (both sub-labels start at the same x0 as the column itself).
        date_col_x0, date_col_x1 = None, None
        for w in all_words:
            if w["text"] in ("Invoice", "Due") and date_col_x0 is None:
                date_col_x0 = w["x0"]
            if w["text"] == "Year" and date_col_x1 is None:
                date_col_x1 = w["x0"]
            if date_col_x0 is not None and date_col_x1 is not None:
                break

        # Group into y-rows with 6 pt tolerance (Crystal Reports may offset
        # words on the same visual line by up to 5 pt)
        row_map: dict = {}
        for w in all_words:
            yk = round(w["top"] / 6) * 6
            row_map.setdefault(yk, []).append(w)

        sorted_ys = sorted(row_map.keys())

        # ── Pass 1: find all APINV rows ──────────────────────────────────────────
        apinv_rows: list = []  # [(yk, invoice_no, voucher_no)]
        for yk in sorted_ys:
            row_ws = row_map[yk]
            # Sort left-to-right so the regex finds "APINV <number>" in order
            row_ws_x = sorted(row_ws, key=lambda w: w["x0"])
            row_tx = " ".join(w["text"] for w in row_ws_x)
            if "APINV" not in row_tx.upper():
                continue

            # Voucher number: 1-4 digit integer immediately before "APINV"
            mv = re.search(r'(?:^|\s)(\d{1,4})\s+APINV\b', row_tx, re.IGNORECASE)
            voucher_no = mv.group(1) if mv else None

            # Regex on joined row text (works when APINV and number share a band).
            # 6 digits covers Proden's invoice numbers (e.g. 308824); 7-10
            # covers Atlantic's and Bourret's.
            m = re.search(r'APINV\s+(\d{6,10})\b', row_tx, re.IGNORECASE)
            if m:
                apinv_rows.append((yk, m.group(1), voucher_no))
                continue

            # Fallback: find "APINV" word, then look right across nearby y-bands
            apinv_x1 = None
            for w in row_ws_x:
                if "APINV" in w["text"].upper():
                    apinv_x1 = w["x1"]
                    break
            if apinv_x1 is not None:
                nearby = [y for y in sorted_ys if abs(y - yk) <= 12]
                found = False
                for ny in nearby:
                    for w in sorted(row_map[ny], key=lambda w: w["x0"]):
                        if w["x0"] >= apinv_x1 - 5 and re.match(r'^\d{6,10}$', w["text"]):
                            apinv_rows.append((yk, w["text"], voucher_no))
                            found = True
                            break
                    if found:
                        break

        # ── Pass 2: extract fields from each bounded block ───────────────────────
        for idx, (yk, invoice_no, voucher_no) in enumerate(apinv_rows):
            next_yk = (apinv_rows[idx + 1][0]
                       if idx + 1 < len(apinv_rows)
                       else max(sorted_ys) + 200)

            block_ys    = [y for y in sorted_ys if yk <= y < next_yk]
            block_words = [w for y in block_ys for w in row_map[y]]
            block_text  = " ".join(w["text"] for w in block_words)

            # Vendor: 10 digits starting with 01 (Atlantic's own vendor id
            # convention) or 04 (seen on Bourret's AP vendor id) — both are
            # accepted since the audit now also covers non-Atlantic suppliers.
            vendor = None
            mv = re.search(r'\b(0[14]\d{8})\b', block_text)
            if mv:
                vendor = mv.group(1)

            # CC: known values only
            cc = None
            cc_end = 0
            for mc in re.finditer(r'\b([A-Z]{2}\d{2})\b', block_text):
                if mc.group(1).upper() in known_ccs:
                    cc = mc.group(1).upper()
                    cc_end = mc.end()
                    break

            # GL: 6 digits starting with 3. Searched only in the text AFTER
            # the CC match (which always precedes GL in the layout) — some
            # suppliers' invoice numbers (e.g. Proden's, like 308824) also
            # happen to be 6 digits starting with 3, and appear earlier in
            # the block, so searching the whole block can match the invoice
            # number instead of the real GL.
            gl = None
            mg = re.search(r'\b(3\d{5})\b', block_text[cc_end:])
            if mg:
                gl = mg.group(1)

            # Invoice date: the date printed ON THE SAME LINE as the APINV /
            # invoice-number row (±6 pt — Crystal Reports row tolerance).
            # Due date: the next date word in the following rows within the
            # block (it sits directly under the invoice date, one line down).
            # Character-based read (handles Party-name overflow into the
            # date column) is tried first; word-based scan is the fallback.
            block_cap = min(yk + 45, next_yk)
            inv_date = _chars_date(yk - 6, yk + 6, date_col_x0, date_col_x1)
            due_date = _chars_date(yk + 6, block_cap, date_col_x0, date_col_x1)

            if inv_date is None:
                same_row_ys = [y for y in sorted_ys if abs(y - yk) <= 6]
                inv_date = _row_date(same_row_ys)
            if due_date is None:
                below_ys = [y for y in sorted_ys if yk + 6 < y <= block_cap]
                due_date = _row_date(below_ys)

            # Total: find the 'Total:' label row (not Sub-Total / Sous-Total).
            # The label and its amount are usually grouped into the same 6pt
            # row bucket, but a sub-pixel vertical offset between the two
            # (seen as small as ~2.75pt) can round them into adjacent buckets
            # — so if the label's own bucket has no amount, widen the search
            # a little rather than falling through to the next 'Total' match
            # (which, for the last voucher in a session, can otherwise pick
            # up the report's own Grand Totals footer instead).
            total_amt = None
            for y in block_ys:
                row_ws2 = row_map[y]
                row_tx2 = " ".join(w["text"] for w in row_ws2).upper()
                if (re.search(r'\bTOTAL\b', row_tx2)
                        and "SUB" not in row_tx2
                        and "SOUS" not in row_tx2):
                    search_ys = [y] + [ny for ny in sorted_ys if 0 < abs(ny - y) <= 8]
                    for sy in search_ys:
                        for w in row_map.get(sy, []):
                            clean = w["text"].replace(",", "")
                            if re.match(r'^\d+\.\d{2}$', clean):
                                val = float(clean)
                                if val >= 10.0:
                                    total_amt = val
                                    break
                        if total_amt is not None:
                            break
                    if total_amt is not None:
                        break

            # Fallback: largest amount ≥ 10 in the block
            if total_amt is None:
                raw_amounts = re.findall(r'\b([\d,]+\.\d{2})\b', block_text)
                amounts_num = sorted({
                    float(a.replace(",", "")) for a in raw_amounts
                    if float(a.replace(",", "")) >= 10.0
                })
                total_amt = amounts_num[-1] if amounts_num else None

            records[invoice_no] = {
                "voucher":      voucher_no,
                "invoice_date": inv_date,
                "due_date":     due_date,
                "cc":           cc,
                "vendor":       vendor,
                "gl":           gl,
                "total":        total_amt,
            }

    except Exception:
        pass

    return records, session_no


def extract_invoice_amounts(pdf_bytes: bytes) -> dict:
    """
    Extract net (subtotal), combined taxes, and total from an Atlantic invoice PDF.
    Returns { "net": str|None, "taxes": float|None, "total": str|None }
    """
    result = {"net": None, "taxes": None, "total": None}
    try:
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            full_text = ""
            for page in pdf.pages:
                full_text += (page.extract_text() or "") + "\n"
        lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]

        taxes_acc = None
        last_total = None

        for line in lines:
            upper = line.upper()
            amounts = re.findall(r'([\d,]+\.\d{2})', line)
            if not amounts:
                continue
            val = amounts[0].replace(",", "")

            if re.search(r'\bSUB\s*TOTAL\b|\bSOUS.?TOTAL\b', upper):
                result["net"] = val

            elif re.search(r'\bGST\b|\bTPS\b|G\.S\.T|T\.P\.S', upper):
                taxes_acc = (taxes_acc or 0.0) + float(val)

            elif re.search(r'\bQST\b|\bTVQ\b|Q\.S\.T|T\.V\.Q', upper):
                taxes_acc = (taxes_acc or 0.0) + float(val)

            elif re.search(r'^\s*TOTAL\b', upper):
                last_total = val

        if taxes_acc is not None:
            result["taxes"] = round(taxes_acc, 2)
        if last_total:
            result["total"] = last_total

        # Fallback: compute missing value from the other two
        net_f   = float(result["net"])   if result["net"]   else None
        total_f = float(result["total"]) if result["total"] else None
        if net_f is not None and total_f is not None:
            computed_taxes = round(total_f - net_f, 2)
            # Use computed taxes if direct extraction is missing or clearly wrong (>1 CAD off)
            if result["taxes"] is None or abs(result["taxes"] - computed_taxes) > 1.0:
                result["taxes"] = computed_taxes

    except Exception:
        pass
    return result


def _page1_text_with_ocr(pdf_bytes: bytes) -> str:
    """Page-1 text, falling back to OCR when the text layer is (nearly)
    empty — the same peek Assign Voucher and AP Audit use to tell suppliers
    apart."""
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        text = pdf.pages[0].extract_text() or ""
    if len(text.strip()) < 200 and OCR_AVAILABLE:
        ocr_text = _ocr_page1_best(pdf_bytes)
        if len(ocr_text.strip()) > len(text.strip()):
            text = ocr_text
    return text


def _word_rows_text(pdf_bytes: bytes) -> list:
    """Page-1 words regrouped into visual rows (left to right), so a label
    and its amount stay on one line even where plain extract_text()
    interleaves a two-column layout (Bourret)."""
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        words = pdf.pages[0].extract_words(x_tolerance=3, y_tolerance=3)
    rows: dict = {}
    for w in words:
        rows.setdefault(round(w["top"] / 4) * 4, []).append(w)
    return [" ".join(w["text"] for w in sorted(rows[k], key=lambda w: w["x0"]))
            for k in sorted(rows)]


def _summary_amounts_from_lines(lines: list) -> dict:
    """Net / GST / QST / total from labelled lines (French or English
    labels). The amount is the LAST 2-decimal number on the line, since
    labels like 'TPS 5%' or a tax registration number come before it."""
    out = {"net": None, "gst": None, "qst": None, "total": None}
    for line in lines:
        upper = line.upper()
        amounts = re.findall(r'(?<![\d.])(\d{1,3}(?:[ ,]\d{3})*\.\d{2}|\d+\.\d{2})(?![\d%])', line)
        if not amounts:
            continue
        val = float(re.sub(r"[ ,]", "", amounts[-1]))
        if re.search(r'\bSUB\s*-?\s*TOTAL\b|\bSOUS\s*-?\s*TOTAL\b', upper):
            if out["net"] is None:
                out["net"] = val
        elif re.search(r'\bGST\b|\bTPS\b|G\.S\.T|T\.P\.S', upper):
            out["gst"] = val if out["gst"] is None else out["gst"]
        elif re.search(r'\bQST\b|\bTVQ\b|Q\.S\.T|T\.V\.Q', upper):
            out["qst"] = val if out["qst"] is None else out["qst"]
        elif re.search(r'^\s*TOTAL\b', upper):
            out["total"] = val
    return out


def _complete_amounts(result: dict) -> None:
    """Fill a missing net/GST/QST/total from the other three, round, and
    flag (in result['error']) amounts that don't add up."""
    n, g, q, t = (result.get(k) for k in ("net", "gst", "qst", "total"))
    if t is None and None not in (n, g, q):
        result["total"] = n + g + q
    elif n is None and None not in (t, g, q):
        result["net"] = t - g - q
    elif q is None and None not in (n, g, t):
        result["qst"] = t - n - g
    elif g is None and None not in (n, q, t):
        result["gst"] = t - n - q
    for k in ("net", "gst", "qst", "total"):
        if result.get(k) is not None:
            result[k] = round(result[k], 2)
    n, g, q, t = (result.get(k) for k in ("net", "gst", "qst", "total"))
    if None not in (n, g, q, t) and abs(n + g + q - t) > 0.02:
        msg = f"Net + GST + QST ({n + g + q:.2f}) ≠ Total ({t:.2f}) — check the PDF"
        result["error"] = f"{result['error']}; {msg}" if result.get("error") else msg


def _blank_summary() -> dict:
    return {
        "invoice_no": None, "vendor": None, "date": None, "po": None, "bol": None,
        "gl": None, "qty": None, "unit_price": None, "net": None, "gst": None, "qst": None, "total": None,
        "error": None,
    }


def _extract_proden_summary(pdf_bytes: bytes, text: str) -> dict:
    """Invoice Summary row for a Les Entreprises Proden invoice. Vendor is
    fixed (or read off the Proden Coding stamp), GL comes from that stamp,
    PO is the 'Bon de commande'; bill of lading / qty / unit price don't
    apply to Proden."""
    result = _blank_summary()
    try:
        if not text.strip():
            text, _ = _proden_get_text(pdf_bytes)
        fields = _proden_parse_fields_from_text(text)
        result["invoice_no"] = fields["invoice_no"]
        result["date"]       = fields["invoice_date"]
        m = re.search(r"Bon\s+de\s+commande\s*:?\s*([A-Z0-9][A-Z0-9-]{3,})", text, re.IGNORECASE)
        if m:
            result["po"] = m.group(1).upper()
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        result.update(_summary_amounts_from_lines(lines))
        if fields["total"] is not None:
            result["total"] = fields["total"]
        m = re.search(r"Sous\s*-?\s*total\s+([\d,]+\.\d{2})", text, re.IGNORECASE)
        if m:
            result["net"] = float(m.group(1).replace(",", ""))
        stamp = _parse_coding_stamp(pdf_bytes)
        result["vendor"] = stamp.get("vendor") or PRODEN_VENDOR
        result["gl"]     = stamp.get("gl")
        _complete_amounts(result)
    except Exception as e:
        result["error"] = str(e)
    return result


def _extract_bourret_summary(pdf_bytes: bytes, text: str) -> dict:
    """Invoice Summary row for a Transport Bourret invoice. Vendor is fixed
    (or read off the Bourret Coding stamp), GL comes from that stamp, and
    the POD number goes in the Bill of Lading column."""
    result = _blank_summary()
    try:
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        result["invoice_no"], result["bol"] = _bourret_extract_ids(lines)
        result["date"] = _bourret_extract_invoice_date(lines)
        try:
            row_lines = _word_rows_text(pdf_bytes)
        except Exception:
            row_lines = []
        amts = _summary_amounts_from_lines(row_lines or lines)
        result.update(amts)
        total = _bourret_extract_total(pdf_bytes)
        if total is not None:
            result["total"] = total
        stamp = _parse_coding_stamp(pdf_bytes)
        result["vendor"] = stamp.get("vendor") or BOURRET_VENDOR
        result["gl"]     = stamp.get("gl")
        _complete_amounts(result)
    except Exception as e:
        result["error"] = str(e)
    return result


def extract_invoice_summary(pdf_bytes: bytes, filename: str = "") -> dict:
    """
    Extract everything the Invoice Summary module needs for manual data
    entry into the accounting system, without opening the PDF: invoice
    number, date, PO (customer order no.), bill of lading, GL, quantity
    shipped, net amount, GST, QST, and total — GST and QST kept as separate
    figures (unlike extract_invoice_amounts' combined "taxes", which is all
    AP Audit needs).

    Atlantic's own invoices print the Quebec tax line as "Quebec PST" (not
    "QST"/"TVQ"), so that's matched here too. Any one of net/total/QST
    missing a direct label match is derived from the other two once GST is
    known, the same fallback extract_invoice_amounts relies on.
    """
    # Proden and Bourret invoices have their own layouts — detect and hand off.
    try:
        peek = _page1_text_with_ocr(pdf_bytes)
    except Exception:
        peek = ""
    kind = _detect_invoice_kind(peek)
    if kind == "proden":
        return _extract_proden_summary(pdf_bytes, peek)
    if kind == "bourret":
        return _extract_bourret_summary(pdf_bytes, peek)

    result = _blank_summary()
    try:
        inv_data = extract_invoice_data(pdf_bytes, filename)
        result["invoice_no"] = inv_data.get("invoice_no")
        result["po"]         = inv_data.get("customer_order")
        result["gl"]         = get_gl(inv_data.get("product_code"))
        result["error"]      = inv_data.get("error")

        # Vendor: taken from the coding stamp when the invoice is already
        # coded (reflects any manual choice made at coding time); otherwise
        # derived with the same rules Invoice Coding uses — type-6 invoices
        # go to the fixed exception vendor, the rest are looked up by the
        # order-number prefix in the vendor table.
        stamp = _parse_coding_stamp(pdf_bytes)
        if stamp.get("vendor"):
            result["vendor"] = stamp["vendor"]
            if stamp.get("gl"):
                result["gl"] = stamp["gl"]
        elif inv_data.get("is_six"):
            result["vendor"] = VENDOR_EXCEPCION
        elif inv_data.get("cc_prefix"):
            result["vendor"], _ = get_vendor_cc(inv_data["cc_prefix"])

        result["date"] = extract_invoice_date(pdf_bytes)
        result["bol"]  = _splitter_extract_bol(inv_data.get("raw_lines") or [])

        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            full_text = ""
            for page in pdf.pages:
                full_text += (page.extract_text() or "") + "\n"
        lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]

        # Qty shipped: each line-item row has the quantity directly before
        # its product code (e.g. "3 PL2030 30# Stage 1 Liner ..." or, when
        # the bill-of-lading number shares the row, "N0091337 11 B2042
        # ..."). Anchored to KNOWN codes (same list extract_invoice_data
        # uses) rather than position, since that varies between layouts;
        # summed across all line items for a multi-line invoice.
        known_codes = sorted(
            [str(r["codigo"]).upper() for r in st.session_state.gl_codes],
            key=len, reverse=True,
        )
        if known_codes:
            qty_re = re.compile(r'\b(\d{1,4})\s+(?:' +
                                 "|".join(re.escape(c) for c in known_codes) + r')\b')
            for line in lines:
                m = qty_re.search(line.upper())
                if m:
                    result["qty"] = (result["qty"] or 0) + int(m.group(1))
                    # Unit price: on the same line-item row, the number right
                    # before the unit (MSF, LB…) that is itself followed by
                    # the row's total amount, e.g. "... 87 IN 86.53 MSF
                    # 19,689.21 984.46" -> 86.53. The second BOL line
                    # ("227.542 MSF 11649 LB") never matches since its
                    # number after the unit has no 2-decimal amount.
                    pm = re.search(r'([\d,]*\d\.\d{1,4})\s+[A-Z]{1,4}\s+[\d,]+\.\d{2}\b',
                                   line[m.end():].upper())
                    if pm:
                        price = pm.group(1).replace(",", "")
                        prices = result["unit_price"] or []
                        if price not in prices:
                            prices.append(price)
                        result["unit_price"] = prices

        last_total = None
        for line in lines:
            upper = line.upper()
            amounts = re.findall(r'([\d,]+\.\d{2})', line)
            if not amounts:
                continue
            val = float(amounts[0].replace(",", ""))

            if re.search(r'\bSUB\s*TOTAL\b|\bSOUS.?TOTAL\b', upper):
                result["net"] = val
            elif re.search(r'\bGST\b|\bTPS\b|G\.S\.T|T\.P\.S', upper):
                result["gst"] = (result["gst"] or 0.0) + val
            elif re.search(r'\bQST\b|\bTVQ\b|Q\.S\.T|T\.V\.Q|\bPST\b', upper):
                result["qst"] = (result["qst"] or 0.0) + val
            elif re.search(r'^\s*TOTAL\b', upper):
                last_total = val
        if last_total is not None:
            result["total"] = last_total

        taxes_known = (result["gst"] is not None) and (result["qst"] is not None)
        if result["total"] is None and result["net"] is not None and taxes_known:
            result["total"] = round(result["net"] + result["gst"] + result["qst"], 2)
        elif result["net"] is None and result["total"] is not None and taxes_known:
            result["net"] = round(result["total"] - result["gst"] - result["qst"], 2)
        elif (result["qst"] is None and result["gst"] is not None
              and result["net"] is not None and result["total"] is not None):
            result["qst"] = round(result["total"] - result["net"] - result["gst"], 2)

        for key in ("net", "gst", "qst", "total"):
            if result[key] is not None:
                result[key] = round(result[key], 2)

    except Exception as e:
        result["error"] = str(e)
    return result


# ─────────────────────────────────────────────────────────────────────────────
# ── STATEMENT RECONCILIATION FUNCTIONS ────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

def _recon_parse_amount(raw) -> "float | None":
    """Parse an amount that may be a number already, or text like '1,234.56' /
    '1,234.56-' (Crystal Reports puts the minus sign for credits at the end)."""
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip().replace(",", "")
    if not s:
        return None
    neg = s.endswith("-")
    if neg:
        s = s[:-1]
    try:
        val = float(s)
    except ValueError:
        return None
    return -val if neg else val


_RECON_GRAND_TOTAL_PAT = re.compile(
    r'Total\s+Ow[a-z]*\s*:?\s*(?:CAD)?\s*([\d,]+\.\d{2})', re.IGNORECASE
)


def _recon_find_grand_total(text: str) -> "float | None":
    """Find the statement's own 'Total Owing' figure in free text, so the UI
    can show it next to the sum of the parsed lines as a sanity check that
    the file was read correctly."""
    m = _RECON_GRAND_TOTAL_PAT.search(text)
    if not m:
        return None
    return _recon_parse_amount(m.group(1))


def parse_atlantic_statement_pdf(pdf_bytes: bytes) -> tuple:
    """
    Parse an Atlantic 'Statement of Account' PDF.
    Each line looks like:
      24-03-26 WPD 87059502 R0015751 37,303.43 37,303.43 143
    (date, type code, invoice #, customer reference / PO, invoice amount,
    balance owing, days). Credit-memo lines carry a trailing '-' on the amount.
    Returns (records, grand_total) — grand_total is the 'Total Owing' figure
    printed on the statement itself, or None if it couldn't be found.
    """
    records = []
    grand_total = None
    line_pat = re.compile(
        r'^(\d{2}-\d{2}-\d{2})\s+([A-Z]{3})\s+(\d{6,9})\s+(\S+)\s+'
        r'([\d,]+\.\d{2}-?)\s+([\d,]+\.\d{2}-?)\s+(\d+)\s*$'
    )
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if grand_total is None:
                grand_total = _recon_find_grand_total(text)
            for line in text.splitlines():
                m = line_pat.match(line.strip())
                if not m:
                    continue
                date_str, typ, inv_no, ref, amount_str, balance_str, day = m.groups()
                try:
                    inv_date = datetime.strptime(date_str, "%d-%m-%y").date()
                except ValueError:
                    inv_date = None
                records.append({
                    "invoice_no": inv_no,
                    "type":       typ,
                    "po_ref":     ref,
                    "invoice_date": inv_date,
                    "amount":     _recon_parse_amount(amount_str),
                    "balance":    _recon_parse_amount(balance_str),
                    "day":        int(day),
                })
    return records, grand_total


def parse_atlantic_statement_excel(file_bytes: bytes) -> tuple:
    """
    Parse the Excel export of the same Atlantic statement (B2Win 'b2win'
    sheet). Columns: CAD marker | date | type | invoice # | cust reference |
    invoice amount | balance owing | day.
    Returns (records, grand_total) — see parse_atlantic_statement_pdf.
    """
    records = []
    grand_total = None
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    ws = wb.active
    for sheet in wb.worksheets:
        if "b2win" in sheet.title.lower():
            ws = sheet
            break

    inv_pat = re.compile(r'^\d{6,9}$')
    for row in ws.iter_rows(values_only=True):
        if not row or len(row) < 8:
            continue
        marker, inv_date, typ, inv_no, ref, amount, balance, day = row[:8]
        if str(marker).strip().upper() != "CAD":
            continue
        if grand_total is None and any("Total" in str(c) for c in row if c):
            # Cells split words arbitrarily (e.g. 'Total Ow' | 'ing ') — join
            # with no separator so the word and the trailing amount line up.
            row_text = "".join(str(c) for c in row if c)
            grand_total = _recon_find_grand_total(row_text)
        if not inv_no or not inv_pat.match(str(inv_no).strip()):
            continue
        if hasattr(inv_date, "date"):
            inv_date = inv_date.date()
        records.append({
            "invoice_no": str(inv_no).strip(),
            "type":       str(typ).strip() if typ else None,
            "po_ref":     str(ref).strip() if ref else None,
            "invoice_date": inv_date if isinstance(inv_date, date) else None,
            "amount":     _recon_parse_amount(amount),
            "balance":    _recon_parse_amount(balance),
            "day":        int(day) if day is not None else None,
        })
    return records, grand_total


def parse_atlantic_statement(filename: str, file_bytes: bytes) -> tuple:
    """Dispatch to the PDF or Excel parser based on the file extension.
    Returns (records, grand_total)."""
    if filename.lower().endswith(".pdf"):
        return parse_atlantic_statement_pdf(file_bytes)
    return parse_atlantic_statement_excel(file_bytes)


def _recon_parse_amount_eu(raw) -> "float | None":
    """Parse a European-style amount — space thousands separator, comma
    decimal (Transport Bourret's statement format), e.g. '1 542,81' ->
    1542.81."""
    if raw is None:
        return None
    s = re.sub(r'\s+', '', str(raw)).replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None


def parse_bourret_statement_pdf(pdf_bytes: bytes) -> tuple:
    """
    Parse a Transport Bourret 'État de compte / Statement' PDF.
    Each line looks like:
      07/21/2026 08/20/2026 14597313 2009575/MDBL236811 1 542,81$
    (invoice date, due date, invoice #, customer reference — often blank,
    sometimes a composite of several tokens — and amount). The reference is
    captured for display only; Bourret's reference is a shipment/BOL number,
    not a PO, so it isn't compared against anything (see check_po in
    RECON_VENDORS).

    Parsed by tokens rather than a single regex: the amount is always the
    last token (ends in ',DD$'); a plain 1-3 digit token right before it is
    a space-grouped thousands prefix ('1 542,81$' -> amount, not part of the
    reference) — everything else between the invoice number and the amount
    is the reference, however many tokens or separators (/, -) it contains.
    A pure regex can't tell a 6-digit numeric reference like '360676' apart
    from a thousands-prefix + amount ('360' + '676 946,01$' both look like
    valid amount shapes) — the token approach resolves it by only ever
    treating a *short* (<=3 digit) trailing token as a thousands group.
    """
    records = []
    grand_total = None
    date_pat        = re.compile(r'^\d{2}/\d{2}/\d{4}$')
    invoice_no_pat  = re.compile(r'^\d{7,9}$')
    amount_end_pat  = re.compile(r'^(\d+),(\d{2})\$$')
    thousands_pat   = re.compile(r'^\d{1,3}$')
    total_pat       = re.compile(r'Total\s+(\d{1,3}(?:\s\d{3})*,\d{2})\$')

    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if grand_total is None:
                m = total_pat.search(text)
                if m:
                    grand_total = _recon_parse_amount_eu(m.group(1))
            for line in text.splitlines():
                tokens = line.strip().split()
                if (len(tokens) < 4
                        or not date_pat.match(tokens[0])
                        or not date_pat.match(tokens[1])
                        or not invoice_no_pat.match(tokens[2])):
                    continue
                date_str, inv_no, rest = tokens[0], tokens[2], tokens[3:]
                if not rest or not amount_end_pat.match(rest[-1]):
                    continue
                amount_tokens = [rest[-1]]
                ref_tokens = rest[:-1]
                if ref_tokens and thousands_pat.match(ref_tokens[-1]):
                    amount_tokens.insert(0, ref_tokens.pop())
                try:
                    inv_date = datetime.strptime(date_str, "%m/%d/%Y").date()
                except ValueError:
                    inv_date = None
                records.append({
                    "invoice_no": inv_no,
                    "type":       None,
                    "po_ref":     " ".join(ref_tokens) or None,
                    "invoice_date": inv_date,
                    "amount":     _recon_parse_amount_eu(" ".join(amount_tokens).rstrip("$")),
                    "balance":    None,
                    "day":        None,
                })
    return records, grand_total


def parse_bourret_statement(filename: str, file_bytes: bytes) -> tuple:
    """Dispatch for Transport Bourret's statement. Only PDF has been seen
    from this vendor so far."""
    if filename.lower().endswith(".pdf"):
        return parse_bourret_statement_pdf(file_bytes)
    raise ValueError("Only PDF statements are supported for Transport Bourret right now.")


_RECON_STATEMENT_DATE_PAT = re.compile(r'\bDate\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})')


def _recon_find_statement_date(text: str) -> "date | None":
    """Find the 'Date : dd/mm/yyyy' as-of date printed in a Proden-style
    statement header. It's the cut-off the vendor aged the statement at, used
    to decide which system invoices *should* have appeared on it."""
    m = _RECON_STATEMENT_DATE_PAT.search(text)
    if not m:
        return None
    d, mth, y = (int(x) for x in m.groups())
    try:
        return date(y, mth, d)
    except ValueError:
        return None


def parse_proden_statement_pdf(pdf_bytes: bytes) -> tuple:
    """
    Parse a Les Entreprises Proden 'État de compte' aging PDF.
    Each line looks like:
      Apr-20-26 305912 MLQD82865 87 / 117 4,799.06
    (invoice date, invoice #, PO#, a "days overdue / days since invoice"
    pair we don't need, and the outstanding amount). The amount is printed
    in whichever of the four aging-bucket columns applies (Courant / 31-60
    / 61-90 / >90 jours), so exactly one amount value appears per line no
    matter which bucket it's in — we don't need to track which column it
    came from for reconciliation purposes.
    The footer totals row has 5 numbers: a grand total followed by the four
    bucket subtotals; the grand total is used for the statement-total
    sanity check.
    Credit notes have no PO# and a negative amount, e.g.
      Nov-19-26 310427 0 / 11 -57.49
    Returns (records, grand_total, statement_date) — statement_date is the
    header's 'Date : dd/mm/yyyy' (None if not found).
    """
    records = []
    grand_total = None
    statement_date = None
    line_pat = re.compile(
        r'^([A-Za-z]{3}-\d{2}-\d{2})\s+(\d{5,7})\s+(?:(\S+)\s+)?\d+\s*/\s*\d+\s+(-?[\d,]+\.\d{2})\s*$'
    )
    total_pat = re.compile(
        r'^([\d,]+\.\d{2})\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s*$'
    )
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if statement_date is None:
                statement_date = _recon_find_statement_date(text)
            for line in text.splitlines():
                line = line.strip()
                if grand_total is None:
                    m_tot = total_pat.match(line)
                    if m_tot:
                        grand_total = _recon_parse_amount(m_tot.group(1))
                        continue
                m = line_pat.match(line)
                if not m:
                    continue
                date_str, inv_no, po_ref, amount_str = m.groups()
                try:
                    inv_date = datetime.strptime(date_str, "%b-%d-%y").date()
                except ValueError:
                    inv_date = None
                records.append({
                    "invoice_no": inv_no,
                    "type":       "Credit" if amount_str.startswith("-") else None,
                    "po_ref":     po_ref,
                    "invoice_date": inv_date,
                    "amount":     _recon_parse_amount(amount_str),
                    "balance":    None,
                    "day":        None,
                })
    return records, grand_total, statement_date


def parse_proden_statement(filename: str, file_bytes: bytes) -> tuple:
    """Dispatch for Proden's statement. Only PDF has been seen from this
    vendor so far."""
    if filename.lower().endswith(".pdf"):
        return parse_proden_statement_pdf(file_bytes)
    raise ValueError("Only PDF statements are supported for Proden right now.")


def parse_distribution_proden_statement_pdf(pdf_bytes: bytes) -> tuple:
    """
    Parse a Distribution Proden Inc. 'État de compte' aging PDF — same
    layout as Les Entreprises Proden's (see parse_proden_statement_pdf),
    with two differences seen in practice:
      - the PO# sometimes has spaces around the hyphen (e.g. 'ML - 320643'
        instead of 'ML-320437'), so it's captured as everything between the
        invoice # and the aging-days fraction rather than a single
        whitespace-free token, then has its internal spaces stripped;
      - invoice numbers are zero-padded to 6 digits on the statement
        ('005201') but stored unpadded in the accounting system ('5201'),
        so leading zeros are stripped for the lookup to match.
    Distribution Proden splits its statement by branch/customer account, so
    a reconciliation is normally built from several of these PDFs (one per
    branch) parsed and combined by the caller before matching against a
    single system extract.
    Like Proden, credit notes may have no PO# and a negative amount.
    Returns (records, grand_total, statement_date).
    """
    records = []
    grand_total = None
    statement_date = None
    line_pat = re.compile(
        r'^([A-Za-z]{3}-\d{2}-\d{2})\s+(\d{5,7})\s+(?:(.+?)\s+)?\d+\s*/\s*\d+\s+(-?[\d,]+\.\d{2})\s*$'
    )
    total_pat = re.compile(
        r'^([\d,]+\.\d{2})\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s*$'
    )
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if statement_date is None:
                statement_date = _recon_find_statement_date(text)
            for line in text.splitlines():
                line = line.strip()
                if grand_total is None:
                    m_tot = total_pat.match(line)
                    if m_tot:
                        grand_total = _recon_parse_amount(m_tot.group(1))
                        continue
                m = line_pat.match(line)
                if not m:
                    continue
                date_str, inv_no, po_ref, amount_str = m.groups()
                try:
                    inv_date = datetime.strptime(date_str, "%b-%d-%y").date()
                except ValueError:
                    inv_date = None
                records.append({
                    "invoice_no": str(int(inv_no)),
                    "type":       "Credit" if amount_str.startswith("-") else None,
                    "po_ref":     re.sub(r'\s+', '', po_ref) if po_ref else None,
                    "invoice_date": inv_date,
                    "amount":     _recon_parse_amount(amount_str),
                    "balance":    None,
                    "day":        None,
                })
    return records, grand_total, statement_date


def parse_distribution_proden_statement(filename: str, file_bytes: bytes) -> tuple:
    """Dispatch for Distribution Proden's statement. Only PDF has been seen
    from this vendor so far."""
    if filename.lower().endswith(".pdf"):
        return parse_distribution_proden_statement_pdf(file_bytes)
    raise ValueError("Only PDF statements are supported for Distribution Proden right now.")


def parse_pyrogaz_statement_pdf(pdf_bytes: bytes) -> tuple:
    """
    Parse a Pyrogaz Inc. 'État de compte' aging PDF.
    Each line looks like:
      29/05/2026 023878 1442.52
    (invoice date, invoice #, outstanding amount — printed in whichever of
    the four aging-bucket columns applies: Courant / 30 jours / 60 jours /
    90 jours, so exactly one amount appears per line). There is no PO /
    customer-reference column at all (see check_po in RECON_VENDORS).
    The footer prints the four bucket subtotals on one line, followed by
    the grand total alone on the next line; the grand total is used for
    the statement-total sanity check.
    Invoice numbers are zero-padded to 6 digits on the statement ('023878')
    but stored unpadded in the accounting system ('23878'), same as
    Distribution Proden — leading zeros are stripped for the lookup to match.
    """
    records = []
    grand_total = None
    line_pat = re.compile(r'^(\d{2}/\d{2}/\d{4})\s+(\d{5,7})\s+([\d,]+\.\d{2})\s*$')
    subtotal_pat = re.compile(
        r'^[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s*$'
    )
    grand_total_pat = re.compile(r'^([\d,]+\.\d{2})\s*$')
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            after_subtotal = False
            for line in text.splitlines():
                line = line.strip()
                if not line:
                    continue
                if subtotal_pat.match(line):
                    after_subtotal = True
                    continue
                if after_subtotal:
                    m_tot = grand_total_pat.match(line)
                    if m_tot:
                        grand_total = _recon_parse_amount(m_tot.group(1))
                    after_subtotal = False
                    continue
                m = line_pat.match(line)
                if not m:
                    continue
                date_str, inv_no, amount_str = m.groups()
                try:
                    inv_date = datetime.strptime(date_str, "%d/%m/%Y").date()
                except ValueError:
                    inv_date = None
                records.append({
                    "invoice_no": str(int(inv_no)),
                    "type":       None,
                    "po_ref":     None,
                    "invoice_date": inv_date,
                    "amount":     _recon_parse_amount(amount_str),
                    "balance":    None,
                    "day":        None,
                })
    return records, grand_total


def parse_pyrogaz_statement(filename: str, file_bytes: bytes) -> tuple:
    """Dispatch for Pyrogaz's statement. Only PDF has been seen from this
    vendor so far."""
    if filename.lower().endswith(".pdf"):
        return parse_pyrogaz_statement_pdf(file_bytes)
    raise ValueError("Only PDF statements are supported for Pyrogaz right now.")


def _recon_to_date(raw) -> "date | None":
    """Coerce a system-extract date cell to a date: it may be a real
    datetime, an Excel serial number (paymentdate comes out as e.g. 46339.0)
    or text."""
    if raw is None or (not isinstance(raw, str) and pd.isna(raw)):
        return None
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    if isinstance(raw, (int, float)):
        if 20000 < raw < 80000:   # plausible Excel serial (1954–2119)
            return date(1899, 12, 30) + timedelta(days=int(raw))
        return None
    try:
        return pd.to_datetime(str(raw).strip(), dayfirst=False).date()
    except (ValueError, TypeError):
        return None


def parse_system_extract(file_bytes: bytes) -> dict:
    """
    Parse the accounting-system AP extract (any vendor — the export is the
    same GL/voucher layout regardless of who the invoices belong to).
    Returns { invoice_no: {"total", "costctr", "paid", "payment_date",
    "invoice_date", "payment_no", "vendor_ref"} }.
    An invoice can span several GL allocation lines (same invoice #, same
    total, different account/cost-centre) — those are collapsed into one
    record; a payment on ANY of its lines marks the invoice as paid.
    """
    df = pd.read_excel(BytesIO(file_bytes))
    cols = {c.strip().lower(): c for c in df.columns}

    def col(*names):
        for n in names:
            if n in cols:
                return cols[n]
        return None

    c_inv   = col("invoice")
    c_total = col("invoicetotal")
    c_cc    = col("costctr")
    c_pay   = col("paymentno")
    c_paydt = col("paymentdate")
    c_invdt = col("invoicedate")
    c_payno = c_pay
    c_narr  = col("narrative")
    if c_inv is None or c_total is None:
        return {}

    records = {}
    for _, row in df.iterrows():
        inv_no = str(row[c_inv]).strip() if pd.notna(row[c_inv]) else ""
        if not inv_no:
            continue
        total = float(row[c_total]) if pd.notna(row[c_total]) else 0.0
        paid  = c_pay is not None and pd.notna(row[c_pay])
        rec = records.get(inv_no)
        if rec is None:
            rec = {
                "invoice_no":   inv_no,
                "total":        total,
                "costctr":      row[c_cc] if c_cc is not None and pd.notna(row[c_cc]) else None,
                "paid":         False,
                "payment_date": None,
                "payment_no":   None,
                "invoice_date": _recon_to_date(row[c_invdt]) if c_invdt is not None else None,
                "vendor_ref":   (str(row[c_narr]).strip()
                                 if c_narr is not None and pd.notna(row[c_narr]) else None),
            }
            records[inv_no] = rec
        if paid:
            rec["paid"] = True
            rec["payment_no"] = str(row[c_payno]).strip()
            if c_paydt is not None and pd.notna(row[c_paydt]):
                rec["payment_date"] = _recon_to_date(row[c_paydt])
    return records


def parse_extraction_excel(file_bytes: bytes) -> dict:
    """
    Parse the invoice-copy tracking Excel (folder listing exported from the
    Atlantic invoices share). Returns { invoice_no: {"po", "location", "filename"} }.
    Expects columns named 'Name' (file name), 'Colonne2' (PO extracted from
    the file name) and 'Colonne4' (folder location relative to the share root).
    """
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}
    header = [str(h).strip() if h else "" for h in rows[0]]

    def idx(*names):
        for n in names:
            if n in header:
                return header.index(n)
        return None

    idx_name = idx("Name")
    idx_po   = idx("Colonne2")
    idx_loc  = idx("Colonne4")
    if idx_name is None:
        return {}

    inv_pat = re.compile(r'^(\d{6,9})\b')
    records = {}
    for row in rows[1:]:
        name = row[idx_name] if idx_name < len(row) else None
        if not name:
            continue
        m = inv_pat.match(str(name).strip())
        if not m:
            continue
        inv_no = m.group(1)
        po  = row[idx_po]  if idx_po  is not None and idx_po  < len(row) else None
        loc = row[idx_loc] if idx_loc is not None and idx_loc < len(row) else None
        records[inv_no] = {
            "po":       str(po).strip() if po else None,
            "location": str(loc).strip() if loc else None,
            "filename": str(name).strip(),
        }
    return records


def reconcile_statement(statement: list, system: dict, extraction: dict, check_po: bool = True) -> dict:
    """
    Drive the reconciliation off the vendor statement (per the workflow: the
    statement is what the vendor sends us, so every line in it must be
    accounted for). For each statement line:
      1. Look it up in the copy-tracking extract by invoice number (this is
         independent of registration status — every entry gets a has_copy /
         extraction_po / location, even when the copy-tracking file wasn't
         supplied at all, in which case has_copy is simply False for all).
      2. Look it up in the system extract by invoice number.
         - Not found            -> pending_registration (has_copy tells you
           whether the file is on hand and just needs entering, or missing
           entirely — no separate top-level bucket for that distinction).
         - Found + amount matches -> matched
         - Found + amount differs -> amount_mismatch
      3. When check_po is True and there's a copy on file, compare its PO
         (from the file name) against the statement's PO/customer-reference
         -> po_mismatch (this can happen on a matched invoice too, not just
         a pending one). Some vendors' "reference" isn't a PO at all (e.g.
         Transport Bourret's is a shipment/BOL number) — check_po=False
         skips this comparison entirely for those.
    """
    buckets = {
        "matched": [], "amount_mismatch": [],
        "pending_registration": [], "po_mismatch": [],
    }
    for line in statement:
        inv_no = line["invoice_no"]
        entry = dict(line)

        ext_rec = extraction.get(inv_no)
        entry["has_copy"]      = ext_rec is not None
        entry["extraction_po"] = ext_rec["po"] if ext_rec else None
        entry["location"]      = ext_rec["location"] if ext_rec else None
        entry["filename"]      = ext_rec["filename"] if ext_rec else None

        if check_po:
            po_a = str(line.get("po_ref") or "").strip().upper()
            po_b = str((ext_rec or {}).get("po") or "").strip().upper()
            entry["po_mismatch"] = bool(ext_rec is not None and po_a and po_b and po_a != po_b)
        else:
            entry["po_mismatch"] = False

        sys_rec = system.get(inv_no)
        if sys_rec is not None:
            entry["registered"]   = True
            entry["system_total"] = sys_rec["total"]
            entry["costctr"]      = sys_rec["costctr"]
            entry["paid"]         = sys_rec["paid"]
            entry["payment_date"] = sys_rec["payment_date"]
            if abs(abs(line["amount"] or 0) - abs(sys_rec["total"] or 0)) > 0.02:
                buckets["amount_mismatch"].append(entry)
            else:
                buckets["matched"].append(entry)
        else:
            entry["registered"] = False
            buckets["pending_registration"].append(entry)

        if entry["po_mismatch"]:
            buckets["po_mismatch"].append(entry)

    return buckets


def find_system_not_on_statement(statement: list, system: dict,
                                 period_start: "date | None", period_end: "date | None") -> list:
    """
    The reverse check of reconcile_statement: invoices registered in the
    system that the vendor's statement does NOT show.
    The system extract usually carries history from earlier periods too
    (invoices already paid and therefore — rightly — gone from the aging
    statement), so only invoices that should still have been open on the
    statement are reported:
      - invoice date within [period_start, period_end] (the statement's own
        date range: by default its oldest invoice up to its as-of date);
        invoices dated after the as-of date belong to the next statement;
      - and not paid on or before period_end (an invoice paid after the
        as-of date was still open on it, so it counts).
    A bound left as None is not applied.
    """
    on_statement = {str(r["invoice_no"]) for r in statement}
    out = []
    for inv_no, rec in system.items():
        if inv_no in on_statement:
            continue
        inv_date = rec.get("invoice_date")
        if inv_date is not None:
            if period_start is not None and inv_date < period_start:
                continue
            if period_end is not None and inv_date > period_end:
                continue
        if rec.get("paid"):
            pay_date = rec.get("payment_date")
            # Paid with no known date, or settled by the as-of date: cleared.
            if pay_date is None or period_end is None or pay_date <= period_end:
                continue
        out.append({
            "invoice_no":   inv_no,
            "invoice_date": inv_date,
            "system_total": rec.get("total"),
            "amount":       rec.get("total"),
            "costctr":      rec.get("costctr"),
            "paid":         rec.get("paid"),
            "payment_no":   rec.get("payment_no"),
            "payment_date": rec.get("payment_date"),
            "vendor_ref":   rec.get("vendor_ref"),
        })
    out.sort(key=lambda r: (r["invoice_date"] or date.min, r["invoice_no"]))
    return out


def build_recon_summary_rows(buckets: dict, statement_total: float, check_po: bool = True) -> list:
    """
    Build the reconciliation summary as a flat, hierarchical list of
    (label, count, amount) rows — mirroring the AP team's own manual
    reconciliation layout: a top-level Total / Reconciled / Not Reconciled
    split with a balancing check, then a breakdown of Not Reconciled by
    whether we have a copy on file, then a 'To Review' section for the
    cross-cutting discrepancy flags. Blank label = section break; None in
    count/amount = leave that cell empty. The PO Mismatch line is omitted
    when check_po is False (vendors whose "reference" isn't a PO).
    """
    matched   = buckets["matched"]
    mismatch  = buckets["amount_mismatch"]
    pending   = buckets["pending_registration"]
    po_mism   = buckets["po_mismatch"]
    pending_with_copy = [r for r in pending if r["has_copy"]]
    pending_no_copy   = [r for r in pending if not r["has_copy"]]

    def amt(rows):
        return round(sum((r.get("amount") or 0) for r in rows), 2)

    mismatch_amt = amt(mismatch)
    # "Reconciled" money-wise means "accounted for in the system" — so its
    # amount includes invoices registered with a discrepancy too (those are
    # still in the system, just flagged in "To Review" for the exact figure).
    # Its count, however, is the clean-match count only, so the discrepancy
    # count is visible on its own line in "To Review" instead of hiding
    # inside "Reconciled". Not Reconciled is simpler: not in the system at
    # all, so count and amount both mean the same population there.
    reconciled_amt      = round(amt(matched) + mismatch_amt, 2)
    not_reconciled_amt  = amt(pending)
    check = round(statement_total - reconciled_amt - not_reconciled_amt, 2)
    check = 0.0 if abs(check) < 0.005 else check

    rows = [
        ("Total Statement",                    len(matched) + len(pending) + len(mismatch), round(statement_total, 2)),
        ("Reconciled",                         len(matched), reconciled_amt),
        ("Not Reconciled",                     len(pending), not_reconciled_amt),
        ("Reconciliation Check",               None, check),
        ("", None, None),
        ("Not Reconciled — breakdown",         None, None),
        ("  Pending Registration (has copy)",  len(pending_with_copy), amt(pending_with_copy)),
        ("  No Copy on File",                  len(pending_no_copy), amt(pending_no_copy)),
        ("", None, None),
        ("To Review",                          None, None),
        ("  Amount Mismatch",                  len(mismatch), mismatch_amt),
    ]
    if check_po:
        rows.append(("  PO Mismatch", len(po_mism), amt(po_mism)))
    sys_only = buckets.get("system_not_on_statement")
    if sys_only is not None:
        # Not part of the statement total / Reconciliation Check — these are
        # system lines the vendor doesn't show at all.
        rows.append(("  In System, Not on Statement", len(sys_only), amt(sys_only)))
    return rows


def make_recon_report(buckets: dict, statement_total: float, grand_total: "float | None",
                       check_po: bool = True) -> bytes:
    """Build the downloadable Excel report: a Summary sheet (hierarchical
    counts/totals plus the statement-total sanity check) plus one sheet per
    category. The PO Mismatch sheet is omitted when check_po is False."""
    sheet_specs = [
        ("Matched",              buckets["matched"]),
        ("Amount Mismatch",      buckets["amount_mismatch"]),
        ("Pending Registration", buckets["pending_registration"]),
    ]
    if check_po:
        sheet_specs.append(("PO Mismatch", buckets["po_mismatch"]))
    sys_only_cols = [
        "invoice_no", "invoice_date", "system_total", "costctr", "paid",
        "payment_no", "payment_date", "vendor_ref",
    ]
    cols = [
        "invoice_no", "type", "invoice_date", "po_ref", "amount", "day",
        "registered", "system_total", "costctr", "paid", "payment_date",
        "has_copy", "extraction_po", "location", "po_mismatch", "filename",
    ]
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary_rows = [
            {"Category": label, "Invoice Count": count, "Total Amount (CAD)": amount}
            for label, count, amount in build_recon_summary_rows(buckets, statement_total, check_po)
        ]
        summary_rows.append({"Category": "", "Invoice Count": None, "Total Amount (CAD)": None})
        summary_rows.append({
            "Category": "Statement Total (per file)" if grand_total is not None
                        else "Statement Total (not found in file)",
            "Invoice Count": None,
            "Total Amount (CAD)": grand_total,
        })
        summary_rows.append({
            "Category": "Sum of Parsed Invoice Lines",
            "Invoice Count": None,
            "Total Amount (CAD)": round(statement_total, 2),
        })
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)
        for label, rows in sheet_specs:
            if rows:
                df = pd.DataFrame(rows)
                df = df[[c for c in cols if c in df.columns]]
            else:
                df = pd.DataFrame(columns=cols)
            df.to_excel(writer, sheet_name=label[:31], index=False)
        if "system_not_on_statement" in buckets:
            rows = buckets["system_not_on_statement"]
            df = pd.DataFrame(rows, columns=sys_only_cols) if rows else pd.DataFrame(columns=sys_only_cols)
            df = df[sys_only_cols]
            start, end = buckets.get("statement_period") or (None, None)
            df.to_excel(writer, sheet_name="In System Not on Statement", index=False, startrow=2)
            ws = writer.sheets["In System Not on Statement"]
            ws.cell(row=1, column=1, value=(
                "Registered in the system, missing from the statement — invoice date "
                f"{start or 'any'} to {end or 'any'}, open on the statement date."
            ))
    buf.seek(0)
    return buf.read()


# Registry of vendors the Reconciliation module can parse a statement for.
# The system extract and the copy-tracking Excel are vendor-agnostic (the
# user exports them already scoped to one vendor), only the statement needs
# a vendor-specific parser — add new vendors here as their templates are built.
# check_po: whether the statement's reference column is a PO worth comparing
# against the copy-tracking file name (False for vendors like Transport
# Bourret, whose reference is a shipment/BOL number, not a PO).
RECON_VENDORS = {
    "atlantic": {"label": "Atlantic Packaging",  "parse_statement": parse_atlantic_statement, "check_po": True},
    "bourret":  {"label": "Transport Bourret",   "parse_statement": parse_bourret_statement,  "check_po": False},
    "proden":   {"label": "Les Entreprises Proden", "parse_statement": parse_proden_statement, "check_po": True},
    "distribution_proden": {"label": "Distribution Proden", "parse_statement": parse_distribution_proden_statement, "check_po": True},
    "pyrogaz":  {"label": "Pyrogaz Inc.",       "parse_statement": parse_pyrogaz_statement,  "check_po": False},
}


# ─────────────────────────────────────────────────────────────────────────────
# CSS STYLES
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
.stTabs [data-baseweb="tab"] { font-size: 15px; font-weight: 600; padding: 8px 18px; }
.inv-card {
    background: #f8f9fa; border-radius: 10px; padding: 14px 18px;
    margin-bottom: 8px; border-left: 5px solid #ccc;
}
.inv-ok   { border-left-color: #28a745 !important; }
.inv-warn { border-left-color: #ffc107 !important; }
.inv-err  { border-left-color: #dc3545 !important; }
.stamp-preview {
    border: 2px solid #cc0000; padding: 8px 12px;
    display: inline-block; background: white;
    font-family: monospace; font-weight: bold; color: #cc0000;
    font-size: 13px; line-height: 1.6; border-radius: 3px;
}
.match-row {
    background: #f0fff4; border-radius: 8px; padding: 10px 14px;
    margin-bottom: 6px; border-left: 4px solid #28a745;
    font-size: 14px;
}
.pending-row {
    background: #fff8f0; border-radius: 8px; padding: 10px 14px;
    margin-bottom: 6px; border-left: 4px solid #ffc107;
    font-size: 14px;
}
.stat-box {
    background: white; border-radius: 10px; padding: 16px 20px;
    text-align: center; box-shadow: 0 1px 4px rgba(0,0,0,0.08);
    border: 1px solid #e9ecef;
}
.stat-num  { font-size: 36px; font-weight: 700; line-height: 1.1; }
.stat-lbl  { font-size: 13px; color: #6c757d; margin-top: 2px; }
.green { color: #28a745; }
.amber { color: #e08000; }
.red   { color: #dc3545; }
.blue  { color: #0d6efd; }
.split-row {
    background: #f8f9fa; border-radius: 8px; padding: 10px 14px;
    margin-bottom: 6px; border-left: 4px solid #0d6efd;
    font-size: 14px;
}
.split-warn {
    border-left-color: #ffc107 !important;
    background: #fffdf0 !important;
}
.module-card [data-testid="stVerticalBlockBorderWrapper"] {
    transition: box-shadow 0.15s ease, transform 0.15s ease;
}
.module-card:hover [data-testid="stVerticalBlockBorderWrapper"] {
    box-shadow: 0 4px 14px rgba(0,0,0,0.12);
    transform: translateY(-2px);
}
.module-icon { font-size: 34px; line-height: 1; }
.module-label { font-size: 17px; font-weight: 700; margin-top: 6px; }
.module-desc  { font-size: 13px; color: #6c757d; margin-top: 2px; min-height: 34px; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# MODULE REGISTRY
# ─────────────────────────────────────────────────────────────────────────────
MODULES = [
    {"key": "splitter", "icon": "✂️",  "label": "Invoice Splitter",  "desc": "Split batch PDFs into individual invoice files."},
    {"key": "bourret",  "icon": "🚛", "label": "Bourret Splitter",  "desc": "Split Transport Bourret AP batches by Invoice + POD."},
    {"key": "matcher",  "icon": "🔗", "label": "Invoice Matcher",   "desc": "Match invoices with POs and merge into one PDF."},
    {"key": "coding",   "icon": "🏷️",  "label": "Invoice Coding",    "desc": "Stamp GL / Cost Centre codes on invoices."},
    {"key": "bourretcoding", "icon": "🧾", "label": "Bourret Coding", "desc": "Bulk-code Transport Bourret invoices (fixed vendor, choose GL & CC)."},
    {"key": "prodencoding", "icon": "📑", "label": "Proden Coding", "desc": "Bulk-code Les Entreprises Proden invoices (fixed vendor, choose GL)."},
    {"key": "couru",    "icon": "📊", "label": "Couru Code",        "desc": "Extract coding data for Couru entry."},
    {"key": "invsummary", "icon": "📝", "label": "Invoice Summary & Voucher", "desc": "Excel summary for manual entry (Atlantic, Proden, Bourret), then stamp the assigned voucher from the audit report."},
    {"key": "audit",    "icon": "🔍", "label": "AP Audit",          "desc": "Validate the A/P voucher audit listing."},
    {"key": "recon",    "icon": "🧮", "label": "Statement Reconciliation", "desc": "Reconcile Atlantic's statement against the system and invoice copies."},
    {"key": "monthend", "icon": "📒", "label": "Month-end 112-000", "desc": "Fill the 112-000 summary, build the Couru list and flag differences from the monthly classeur."},
    {"key": "payment",  "icon": "💳", "label": "Payment Packager",  "desc": "Bundle invoices into payment batches."},
    {"key": "database", "icon": "🗄️",  "label": "Database",          "desc": "Manage vendors, GL codes & users."},
    {"key": "settings", "icon": "⚙️",  "label": "Settings",          "desc": "Configure the coding stamp position."},
]

# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 📂 Modules")
    nav_labels = ["🏠 Home"] + [f"{m['icon']} {m['label']}" for m in MODULES]
    nav_keys   = [None] + [m["key"] for m in MODULES]
    nav_idx    = nav_keys.index(st.session_state.active_module) \
        if st.session_state.active_module in nav_keys else 0
    picked = st.selectbox("Go to", nav_labels, index=nav_idx, label_visibility="collapsed")
    picked_key = nav_keys[nav_labels.index(picked)]
    if picked_key != st.session_state.active_module:
        st.session_state.active_module = picked_key
        st.rerun()

    st.divider()
    st.markdown("## ⚙️ Work Session")

    user_list = st.session_state.usuarios + ["✏️ Other..."]
    sel_idx = st.selectbox(
        "👤 Posted By",
        range(len(user_list)),
        format_func=lambda x: user_list[x],
    )
    if user_list[sel_idx] == "✏️ Other...":
        current_user = st.text_input("Name:", placeholder="Enter name")
    else:
        current_user = user_list[sel_idx]

    coding_date = st.date_input("📅 Coding Date", value=date.today())

    st.divider()

    n_proc = len(st.session_state.processed)
    st.metric("Coded Invoices", n_proc)

    if n_proc > 0:
        # Built on demand instead of on every rerun of every page (this
        # sidebar renders app-wide) — embedding a large ZIP's bytes in
        # every single screen update is what was stalling the browser on
        # big batches (see the "Prepare ZIP" button in Coding results).
        _sidebar_zip_sig = tuple(item["filename"] for item in st.session_state.processed)
        if st.session_state.get("sidebar_zip_ready_sig") == _sidebar_zip_sig:
            zip_bytes = _get_processed_zip()
            st.download_button(
                f"⬇️ Download ZIP (all) — {len(zip_bytes) / 1_048_576:.1f} MB",
                data=zip_bytes,
                file_name=f"invoices_{date.today().strftime('%Y%m%d')}.zip",
                mime="application/zip",
                use_container_width=True,
                key="sidebar_zip_dl_ready",
            )
        else:
            if st.button("📦 Prepare ZIP (all)", use_container_width=True,
                         help="Builds the ZIP only when asked, instead of sending it "
                              "on every screen — avoids the browser stalling."):
                st.session_state.sidebar_zip_ready_sig = _sidebar_zip_sig
                st.rerun()
        if st.button("🗑️ Clear all results", use_container_width=True, type="secondary"):
            st.session_state.processed = []
            st.session_state.coding_dl_selected = None
            st.session_state.sidebar_zip_ready_sig = None
            st.rerun()

    st.divider()

    with st.expander("💾 Save / Load Database"):
        db_export = {
            "proveedores":     st.session_state.proveedores,
            "gl_codes":        st.session_state.gl_codes,
            "usuarios":        st.session_state.usuarios,
        }
        st.download_button(
            "⬇️ Export DB (JSON)",
            data=json.dumps(db_export, indent=2, ensure_ascii=False),
            file_name="invoice_db.json",
            mime="application/json",
            use_container_width=True,
        )
        db_upload = st.file_uploader("📥 Import DB (JSON)", type=["json"], key="db_import")
        if db_upload:
            try:
                db = json.loads(db_upload.read())
                if "proveedores"    in db: st.session_state.proveedores    = db["proveedores"]
                if "gl_codes"       in db: st.session_state.gl_codes       = db["gl_codes"]
                if "usuarios"       in db: st.session_state.usuarios       = db["usuarios"]
                report_persist(*persist_db())
                st.success("✅ Database loaded")
            except Exception as e:
                st.error(f"Error: {e}")

# ─────────────────────────────────────────────────────────────────────────────
# MAIN HEADER
# ─────────────────────────────────────────────────────────────────────────────
active_module = st.session_state.active_module

if active_module is None:
    st.markdown("""
    <h1 style='margin-bottom:0'>📄 Atlantic — Invoice Tools</h1>
    <p style='color:gray;margin-top:4px'>Pick a module to get started</p>
    """, unsafe_allow_html=True)

    n_cols = 4
    rows = [MODULES[i:i + n_cols] for i in range(0, len(MODULES), n_cols)]
    for row in rows:
        cols = st.columns(n_cols)
        for col, mod in zip(cols, row):
            with col:
                st.markdown('<div class="module-card">', unsafe_allow_html=True)
                with st.container(border=True):
                    st.markdown(
                        f"<div class='module-icon'>{mod['icon']}</div>"
                        f"<div class='module-label'>{mod['label']}</div>"
                        f"<div class='module-desc'>{mod['desc']}</div>",
                        unsafe_allow_html=True,
                    )
                    if st.button("Open →", key=f"open_{mod['key']}", use_container_width=True):
                        st.session_state.active_module = mod["key"]
                        st.rerun()
                st.markdown('</div>', unsafe_allow_html=True)
else:
    active_mod = next(m for m in MODULES if m["key"] == active_module)
    col_home, col_title = st.columns([1, 6])
    with col_home:
        if st.button("🏠 Home", use_container_width=True):
            st.session_state.active_module = None
            st.rerun()
    with col_title:
        st.markdown(
            f"<h2 style='margin:2px 0 0 0'>{active_mod['icon']} {active_mod['label']}</h2>",
            unsafe_allow_html=True,
        )
    st.divider()

# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 — INVOICE SPLITTER
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "splitter":
    st.subheader("✂️ Split Batch Invoice PDFs")
    st.markdown(
        "Upload one or more **batch PDFs** from Atlantic (each may contain multiple invoices). "
        "The tool will detect each invoice automatically, split them into individual PDFs, "
        "and name each file as **`{Invoice No} {CC} {Bill of Lading}.pdf`** — "
        "ready to use directly in the Matcher tab."
    )

    col_up, col_clear = st.columns([5, 1])
    with col_up:
        split_uploads = st.file_uploader(
            "Drag or select one or more batch PDFs",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"split_uploader_{st.session_state.splitter_upload_key}",
        )
    with col_clear:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🗑️ Clear", use_container_width=True, key="split_clear"):
            st.session_state.splitter_results  = []
            st.session_state.splitter_zip      = None
            st.session_state.splitter_upload_key += 1
            st.rerun()

    if split_uploads:
        # Scanned batches have no text layer — detect that up front (once
        # per upload set) and, if found, offer a rotation preview/selector.
        # Scanners often output pages sideways; getting this wrong would
        # silently OCR (and save) every invoice upside down, so it's
        # confirmed visually rather than fully automatic.
        upload_sig = tuple((f.name, f.size) for f in split_uploads)
        if st.session_state.get("_splitter_preview_sig") != upload_sig:
            st.session_state["_splitter_preview_sig"] = upload_sig
            scanned_bytes = None
            for f in split_uploads:
                fb = f.getvalue()
                with pdfplumber.open(BytesIO(fb)) as pdf:
                    sample_text = "".join((p.extract_text() or "") for p in pdf.pages[:3])
                if len(sample_text.strip()) < 30:
                    scanned_bytes = fb
                    break
            st.session_state["_splitter_scanned_sample"] = scanned_bytes
            st.session_state["splitter_rotation"] = (
                _splitter_suggest_rotation(scanned_bytes)
                if scanned_bytes and OCR_AVAILABLE else 0
            )

        scanned_sample = st.session_state.get("_splitter_scanned_sample")
        rotation = 0
        if scanned_sample and OCR_AVAILABLE:
            st.info(
                "📷 Detected a scanned PDF (no digital text) — OCR will be used to read it. "
                "**Click the thumbnail that looks upright** before splitting (applies to all "
                "scanned files in this batch). The auto-suggested one is only a guess — "
                "OCR can sometimes misread text even at the wrong angle, so please verify visually."
            )
            base_preview = _splitter_render_page_image(scanned_sample, 1, dpi=100)
            rot_options = [0, 90, 180, 270]
            if base_preview is not None:
                thumb_cols = st.columns(4)
                for col, angle in zip(thumb_cols, rot_options):
                    with col:
                        thumb = base_preview.rotate(angle, expand=True) if angle else base_preview
                        st.image(thumb, caption=f"{angle}°" if angle else "0° (no change)",
                                  use_container_width=True)
            rotation = st.radio(
                "Rotation to apply",
                options=rot_options,
                index=rot_options.index(st.session_state.get("splitter_rotation", 0)),
                format_func=lambda a: f"{a}°" if a else "0° (no change)",
                horizontal=True,
                key="splitter_rotation_radio",
            )
            st.session_state["splitter_rotation"] = rotation
        elif scanned_sample and not OCR_AVAILABLE:
            st.warning(
                "⚠️ This PDF looks scanned (no digital text) but OCR isn't available in "
                "this environment — invoices won't be detected."
            )

        do_split = st.button("✂️ Split Invoices", type="primary", use_container_width=False)

        if do_split:
            st.session_state.splitter_results = []
            st.session_state.splitter_zip     = None
            all_results = []
            prog = st.progress(0, text="Processing…")

            for f_idx, f in enumerate(split_uploads):
                prog.progress((f_idx) / len(split_uploads),
                              text=f"Splitting {f.name}…")

                def _split_progress(cur_page, total_pg, _fname=f.name, _fi=f_idx):
                    frac = (_fi + (cur_page / total_pg if total_pg else 1)) / len(split_uploads)
                    prog.progress(min(frac, 0.999),
                                  text=f"OCR {_fname}: page {cur_page}/{total_pg}…")

                try:
                    batch_results = split_batch_pdf(
                        f.read(), rotation=rotation, progress_callback=_split_progress
                    )
                    for r in batch_results:
                        r["source_file"] = f.name
                    all_results.extend(batch_results)
                except Exception as e:
                    st.error(f"Error processing **{f.name}**: {e}")

            prog.progress(1.0, text="✅ Done")
            st.session_state.splitter_results = all_results
            if all_results:
                st.session_state.splitter_zip = make_splitter_zip(all_results)
            st.rerun()

    # ── Results display ───────────────────────────────────────────────────────
    results = st.session_state.splitter_results

    if results:
        n_ok   = sum(1 for r in results if not r["warning"])
        n_warn = sum(1 for r in results if r["warning"])

        # Summary stats
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown(
                f"<div class='stat-box'>"
                f"<div class='stat-num blue'>{len(results)}</div>"
                f"<div class='stat-lbl'>Invoices detected</div></div>",
                unsafe_allow_html=True,
            )
        with c2:
            st.markdown(
                f"<div class='stat-box'>"
                f"<div class='stat-num green'>{n_ok}</div>"
                f"<div class='stat-lbl'>Ready to download</div></div>",
                unsafe_allow_html=True,
            )
        with c3:
            st.markdown(
                f"<div class='stat-box'>"
                f"<div class='stat-num amber'>{n_warn}</div>"
                f"<div class='stat-lbl'>Need review</div></div>",
                unsafe_allow_html=True,
            )

        st.markdown("<br>", unsafe_allow_html=True)

        # Download all ZIP
        if st.session_state.splitter_zip:
            st.download_button(
                f"⬇️ Download all as ZIP ({len(results)} invoices)",
                data=st.session_state.splitter_zip,
                file_name=f"split_invoices_{date.today().strftime('%Y%m%d')}.zip",
                mime="application/zip",
                type="primary",
            )

        st.divider()

        # Per-invoice rows
        for row_idx, item in enumerate(results):
            row_cls = "split-row split-warn" if item["warning"] else "split-row"
            icon    = "⚠️" if item["warning"] else "✅"

            col_info, col_dl = st.columns([5, 1])
            with col_info:
                pages_str = ", ".join(str(p) for p in item["source_pages"])
                page_lbl  = f"{item['page_count']} page{'s' if item['page_count'] > 1 else ''}"
                warn_html = (
                    f"<br><span style='color:#e08000;font-size:12px'>{item['warning']}</span>"
                    if item["warning"] else ""
                )
                st.markdown(
                    f"<div class='{row_cls}'>"
                    f"{icon} <b>{item['filename']}</b>"
                    f"&nbsp;&nbsp;|&nbsp;&nbsp;"
                    f"Invoice: <code>{item['invoice_no']}</code> &nbsp; "
                    f"CC: <code>{item['cc']}</code> &nbsp; "
                    f"BOL: <code>{item['bol']}</code> &nbsp; "
                    f"· {page_lbl} (source p. {pages_str})"
                    f"{warn_html}"
                    f"</div>",
                    unsafe_allow_html=True,
                )
            with col_dl:
                st.download_button(
                    "⬇️",
                    data=item["pdf_bytes"],
                    file_name=item["filename"],
                    mime="application/pdf",
                    key=f"spdl_{row_idx}",
                    use_container_width=True,
                    help=f"Download {item['filename']}",
                )

    elif not split_uploads:
        st.info("📂 Upload one or more Atlantic batch PDFs to get started.")


# ══════════════════════════════════════════════════════════════════════════════
# TAB 1B — BOURRET SPLITTER
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "bourret":
    st.subheader("🚛 Split Transport Bourret AP Batches")
    st.markdown(
        "Upload one or more **Transport Bourret voucher batch PDFs** (each invoice is "
        "2 pages — the invoice itself, then its backup/POD page). The tool detects each "
        "invoice automatically and names each file as **`{Invoice No} EV {POD No}.pdf`**."
    )

    col_up, col_clear = st.columns([5, 1])
    with col_up:
        bourret_uploads = st.file_uploader(
            "Drag or select one or more Bourret batch PDFs",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"bourret_uploader_{st.session_state.bourret_upload_key}",
        )
    with col_clear:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🗑️ Clear", use_container_width=True, key="bourret_clear"):
            st.session_state.bourret_results   = []
            st.session_state.bourret_zip       = None
            st.session_state.bourret_upload_key += 1
            st.rerun()

    if bourret_uploads:
        upload_sig = tuple((f.name, f.size) for f in bourret_uploads)
        if st.session_state.get("_bourret_preview_sig") != upload_sig:
            st.session_state["_bourret_preview_sig"] = upload_sig
            scanned_bytes = None
            for f in bourret_uploads:
                fb = f.getvalue()
                with pdfplumber.open(BytesIO(fb)) as pdf:
                    sample_text = "".join((p.extract_text() or "") for p in pdf.pages[:3])
                if len(sample_text.strip()) < 30:
                    scanned_bytes = fb
                    break
            st.session_state["_bourret_scanned_sample"] = scanned_bytes
            st.session_state["bourret_rotation"] = (
                _bourret_suggest_rotation(scanned_bytes)
                if scanned_bytes and OCR_AVAILABLE else 0
            )

        scanned_sample = st.session_state.get("_bourret_scanned_sample")
        rotation = 0
        if scanned_sample and OCR_AVAILABLE:
            st.info(
                "📷 Detected a scanned PDF (no digital text) — OCR will be used to read it. "
                "**Click the thumbnail that looks upright** before splitting (applies to all "
                "scanned files in this batch)."
            )
            base_preview = _splitter_render_page_image(scanned_sample, 1, dpi=100)
            rot_options = [0, 90, 180, 270]
            if base_preview is not None:
                thumb_cols = st.columns(4)
                for col, angle in zip(thumb_cols, rot_options):
                    with col:
                        thumb = base_preview.rotate(angle, expand=True) if angle else base_preview
                        st.image(thumb, caption=f"{angle}°" if angle else "0° (no change)",
                                  use_container_width=True)
            rotation = st.radio(
                "Rotation to apply",
                options=rot_options,
                index=rot_options.index(st.session_state.get("bourret_rotation", 0)),
                format_func=lambda a: f"{a}°" if a else "0° (no change)",
                horizontal=True,
                key="bourret_rotation_radio",
            )
            st.session_state["bourret_rotation"] = rotation
        elif scanned_sample and not OCR_AVAILABLE:
            st.warning(
                "⚠️ This PDF looks scanned (no digital text) but OCR isn't available in "
                "this environment — invoices won't be detected."
            )

        do_split_bourret = st.button("✂️ Split Invoices", type="primary",
                                      use_container_width=False, key="bourret_split_btn")

        if do_split_bourret:
            st.session_state.bourret_results = []
            st.session_state.bourret_zip     = None
            all_results = []
            prog = st.progress(0, text="Processing…")

            for f_idx, f in enumerate(bourret_uploads):
                prog.progress((f_idx) / len(bourret_uploads),
                              text=f"Splitting {f.name}…")

                def _bourret_progress(cur_page, total_pg, _fname=f.name, _fi=f_idx):
                    frac = (_fi + (cur_page / total_pg if total_pg else 1)) / len(bourret_uploads)
                    prog.progress(min(frac, 0.999),
                                  text=f"OCR {_fname}: page {cur_page}/{total_pg}…")

                try:
                    batch_results = split_bourret_batch_pdf(
                        f.read(), rotation=rotation, progress_callback=_bourret_progress
                    )
                    for r in batch_results:
                        r["source_file"] = f.name
                    all_results.extend(batch_results)
                except Exception as e:
                    st.error(f"Error processing **{f.name}**: {e}")

            prog.progress(1.0, text="✅ Done")
            st.session_state.bourret_results = all_results
            if all_results:
                st.session_state.bourret_zip = make_bourret_zip(all_results)
            st.rerun()

    # ── Results display ───────────────────────────────────────────────────────
    bourret_results = st.session_state.bourret_results

    if bourret_results:
        n_ok   = sum(1 for r in bourret_results if not r["warning"])
        n_warn = sum(1 for r in bourret_results if r["warning"])

        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown(
                f"<div class='stat-box'>"
                f"<div class='stat-num blue'>{len(bourret_results)}</div>"
                f"<div class='stat-lbl'>Invoices detected</div></div>",
                unsafe_allow_html=True,
            )
        with c2:
            st.markdown(
                f"<div class='stat-box'>"
                f"<div class='stat-num green'>{n_ok}</div>"
                f"<div class='stat-lbl'>Ready to download</div></div>",
                unsafe_allow_html=True,
            )
        with c3:
            st.markdown(
                f"<div class='stat-box'>"
                f"<div class='stat-num amber'>{n_warn}</div>"
                f"<div class='stat-lbl'>Need review</div></div>",
                unsafe_allow_html=True,
            )

        st.markdown("<br>", unsafe_allow_html=True)

        if st.session_state.bourret_zip:
            st.download_button(
                f"⬇️ Download all as ZIP ({len(bourret_results)} invoices)",
                data=st.session_state.bourret_zip,
                file_name=f"bourret_invoices_{date.today().strftime('%Y%m%d')}.zip",
                mime="application/zip",
                type="primary",
                key="bourret_zip_dl",
            )

        st.divider()

        for row_idx, item in enumerate(bourret_results):
            row_cls = "split-row split-warn" if item["warning"] else "split-row"
            icon    = "⚠️" if item["warning"] else "✅"

            col_info, col_dl = st.columns([5, 1])
            with col_info:
                pages_str = ", ".join(str(p) for p in item["source_pages"])
                page_lbl  = f"{item['page_count']} page{'s' if item['page_count'] > 1 else ''}"
                warn_html = (
                    f"<br><span style='color:#e08000;font-size:12px'>{item['warning']}</span>"
                    if item["warning"] else ""
                )
                st.markdown(
                    f"<div class='{row_cls}'>"
                    f"{icon} <b>{item['filename']}</b>"
                    f"&nbsp;&nbsp;|&nbsp;&nbsp;"
                    f"Invoice: <code>{item['invoice_no']}</code> &nbsp; "
                    f"POD: <code>{item['pod_no']}</code> &nbsp; "
                    f"· {page_lbl} (source p. {pages_str})"
                    f"{warn_html}"
                    f"</div>",
                    unsafe_allow_html=True,
                )
            with col_dl:
                st.download_button(
                    "⬇️",
                    data=item["pdf_bytes"],
                    file_name=item["filename"],
                    mime="application/pdf",
                    key=f"bourretdl_{row_idx}",
                    use_container_width=True,
                    help=f"Download {item['filename']}",
                )

    elif not bourret_uploads:
        st.info("📂 Upload one or more Transport Bourret batch PDFs to get started.")


# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 — INVOICE MATCHER
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "matcher":
    st.subheader("🔗 Invoice & PO Matcher")
    st.markdown(
        "Upload your invoice PDFs and your PO (Purchase Order) PDFs. "
        "The tool will match them by PO number, flatten both documents to ensure "
        "consistent rendering, merge them into a single PDF, and package everything for download."
    )

    if not PIKEPDF_AVAILABLE:
        st.warning(
            "⚠️ **pikepdf** is not installed. Flattening will use rasterization (pdf2image) as fallback. "
            "Add `pikepdf` to `requirements.txt` for best results."
        )

    st.info(
        "📋 **Expected invoice filename format:** `{Invoice No} {Cost Centre} {PO Number}.pdf`  \n"
        "Example: `82196530 ML V0020978.pdf`  →  will search for PO file `V0020978.pdf`  \n"
        "🔗 **One backup, several numbers:** separate the numbers in the PO filename with a space "
        "(or `_`) — `5249 M-16300.pdf` matches invoices ending in `5249` **or** `M-16300` (hyphen optional)."
    )

    col_inv, col_po = st.columns(2)
    with col_inv:
        st.markdown("**📄 Invoice PDFs**")
        inv_files = st.file_uploader(
            "Upload invoices",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"match_inv_{st.session_state.matcher_upload_key}",
            label_visibility="collapsed",
        )
        if inv_files:
            st.caption(f"{len(inv_files)} invoice(s) loaded")

    with col_po:
        st.markdown("**📦 PO PDFs**")
        po_files = st.file_uploader(
            "Upload POs",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"match_po_{st.session_state.matcher_upload_key}",
            label_visibility="collapsed",
        )
        if po_files:
            st.caption(f"{len(po_files)} PO(s) loaded")

    col_run, col_clr, _ = st.columns([2, 2, 5])
    with col_run:
        run_match = st.button(
            "🔗 Run Matching",
            type="primary",
            use_container_width=True,
            disabled=not bool(inv_files),
        )
    with col_clr:
        if st.button("🗑️ Clear results", use_container_width=True):
            st.session_state.matcher_results    = None
            st.session_state.matcher_zip        = None
            st.session_state.matcher_upload_key += 1
            st.rerun()

    if run_match and inv_files:
        if not po_files:
            st.warning("⚠️ No PO files uploaded — all invoices will be marked as pending.")

        prog_bar  = st.progress(0, text="Matching…")
        prog_text = st.empty()

        def _progress(cur, tot, fname):
            prog_bar.progress((cur + 1) / tot, text=f"Processing {fname}…")
            prog_text.caption(f"({cur + 1}/{tot})")

        results = run_matching(inv_files, po_files or [], progress_callback=_progress)
        prog_bar.progress(1.0, text="✅ Done")
        prog_text.empty()

        st.session_state.matcher_results = results
        st.session_state.matcher_zip     = results["zip_bytes"]
        st.rerun()

    # ── Results ────────────────────────────────────────────────────────────────
    if st.session_state.matcher_results:
        results     = st.session_state.matcher_results
        matched     = results["matched"]
        pending     = results["pending"]
        unmatched_po = results["unmatched_po"]

        # Stats
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown(
                f"<div class='stat-box'><div class='stat-num green'>{len(matched)}</div>"
                f"<div class='stat-lbl'>Matched</div></div>",
                unsafe_allow_html=True,
            )
        with c2:
            st.markdown(
                f"<div class='stat-box'><div class='stat-num amber'>{len(pending)}</div>"
                f"<div class='stat-lbl'>Unmatched invoices</div></div>",
                unsafe_allow_html=True,
            )
        with c3:
            st.markdown(
                f"<div class='stat-box'><div class='stat-num blue'>{len(unmatched_po)}</div>"
                f"<div class='stat-lbl'>Unused POs</div></div>",
                unsafe_allow_html=True,
            )

        st.markdown("<br>", unsafe_allow_html=True)

        if st.session_state.matcher_zip:
            st.download_button(
                "⬇️ Download all results (ZIP)",
                data=st.session_state.matcher_zip,
                file_name=f"matched_invoices_{date.today().strftime('%Y%m%d')}.zip",
                mime="application/zip",
                type="primary",
            )

        st.divider()

        if matched:
            with st.expander(f"✅ Matched ({len(matched)})", expanded=True):
                with zipfile.ZipFile(BytesIO(st.session_state.matcher_zip)) as zf:
                    for item in matched:
                        col1, col2 = st.columns([5, 1])
                        with col1:
                            st.markdown(
                                f"<div class='match-row'>"
                                f"✅ <b>{item['invoice_name']}</b>"
                                f"&nbsp;&nbsp;+&nbsp;&nbsp;"
                                f"📦 <code>{item['po_name']}</code>"
                                f"</div>",
                                unsafe_allow_html=True,
                            )
                        with col2:
                            st.download_button(
                                "⬇️",
                                data=zf.read(f"matched/{item['invoice_name']}"),
                                file_name=item["invoice_name"],
                                mime="application/pdf",
                                key=f"mdl_{item['invoice_name']}",
                                use_container_width=True,
                            )

        if pending:
            with st.expander(f"⚠️ Unmatched Invoices ({len(pending)})", expanded=True):
                st.caption("These invoices had no corresponding PO file.")
                for item in pending:
                    st.markdown(
                        f"<div class='pending-row'>"
                        f"📄 <b>{item['invoice_name']}</b>"
                        f"&nbsp;&nbsp;|&nbsp;&nbsp;"
                        f"PO searched: <code>{item['po_id']}</code>"
                        f"&nbsp;&nbsp;—&nbsp;&nbsp;"
                        f"{item['reason']}"
                        f"</div>",
                        unsafe_allow_html=True,
                    )

        if unmatched_po:
            with st.expander(f"📦 Unused POs ({len(unmatched_po)})"):
                st.caption("These PO files were uploaded but no invoice referenced them.")
                for po_name in unmatched_po:
                    st.markdown(f"- `{po_name}.pdf`")


# ══════════════════════════════════════════════════════════════════════════════
# TAB 3 — INVOICE CODING (upload + review + results unified)
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "coding":
    if "upload_key" not in st.session_state:
        st.session_state.upload_key = 0

    # ── Top toolbar: upload + clear all ──────────────────────────────────────
    col_up, col_clear_upload, col_clear_all = st.columns([5, 1, 1])
    with col_up:
        uploaded = st.file_uploader(
            "Drag or select one or more PDFs",
            type=["pdf"],
            accept_multiple_files=True,
            help="Supports bulk upload. Only the first page of each invoice is stamped.",
            key=f"uploader_{st.session_state.upload_key}",
        )
    with col_clear_upload:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🗑️ Clear\nfiles", use_container_width=True,
                     help="Remove uploaded files to load a new batch"):
            st.session_state.upload_key += 1
            st.rerun()
    with col_clear_all:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🗑️ Clear\nall", use_container_width=True,
                     help="Clear uploaded files AND all coded results"):
            st.session_state.processed    = []
            st.session_state.coding_dl_selected = None
            st.session_state.upload_key  += 1
            st.rerun()

    # ── Upload / review section ───────────────────────────────────────────────
    if not uploaded:
        st.session_state.pop("_inv_ui_cache", None)
        st.session_state.pop("_inv_ui_sig", None)
        if not st.session_state.processed:
            st.info("📂 Upload invoices to get started. You can select multiple files at once.")
    else:
        st.success(f"✅ **{len(uploaded)} file(s)** loaded — analyzing…")
        st.divider()

        # Re-parse PDFs only when files OR the GL/vendor database changes
        _sig = (
            tuple((f.name, f.size) for f in uploaded),
            tuple(r["codigo"] for r in st.session_state.gl_codes),
            tuple(r["prefijo"] for r in st.session_state.proveedores),
        )
        if _sig != st.session_state.get("_inv_ui_sig"):
            _inv_ui = []
            for f in uploaded:
                raw = f.read()
                data = extract_invoice_data(raw, f.name)
                data["filename"] = f.name
                data["raw_bytes"] = raw
                is_six = data.get("is_six", False)
                if is_six:
                    data["vendor_auto"] = VENDOR_EXCEPCION
                    prefix = data.get("cc_prefix")
                    _, c = get_vendor_cc(prefix) if prefix else (None, None)
                    data["cc_auto"]  = c
                    data["needs_cc"] = (c is None)
                else:
                    prefix = data.get("cc_prefix")
                    v, c = get_vendor_cc(prefix) if prefix else (None, None)
                    data["vendor_auto"] = v
                    data["cc_auto"]     = c
                    data["needs_cc"]    = (v is None or c is None)
                data["gl_auto"] = get_gl(data.get("product_code"))
                _inv_ui.append(data)
            st.session_state["_inv_ui_cache"] = _inv_ui
            st.session_state["_inv_ui_sig"]   = _sig
        invoices_ui = st.session_state["_inv_ui_cache"]

        resolved_cc     = {}
        resolved_vendor = {}
        resolved_gl     = {}

        n_auto   = sum(
            1 for inv in invoices_ui
            if not inv.get("error")
            and (inv.get("invoice_no") or inv.get("customer_order"))
            and not inv["needs_cc"]
            and inv.get("gl_auto")
        )
        n_review = len(invoices_ui) - n_auto

        if n_auto:
            st.success(f"✅ {n_auto} invoice(s) auto-coded — no review needed.")
        if n_review:
            st.warning(f"⚠️ {n_review} invoice(s) require manual input — review below before coding.")

        for idx, inv in enumerate(invoices_ui):
            has_err    = inv.get("error") or (not inv.get("invoice_no") and not inv.get("customer_order"))
            needs_input = inv["needs_cc"] or not inv.get("gl_auto")
            auto_coded  = not has_err and not needs_input

            if auto_coded:
                # Pre-populate resolved dicts; no UI needed
                resolved_vendor[idx] = VENDOR_EXCEPCION if inv.get("is_six") else inv["vendor_auto"]
                resolved_cc[idx]     = inv["cc_auto"]
                resolved_gl[idx]     = inv["gl_auto"]
                continue

            icon = "❌" if has_err else "⚠️"
            with st.expander(f"{icon}  {inv['filename']}", expanded=True):
                c1, c2, c3 = st.columns([1.2, 1.2, 1])

                with c1:
                    st.markdown("**📑 Extracted from PDF**")
                    st.write(f"Invoice No: `{inv.get('invoice_no') or '—'}`")
                    st.write(f"Customer Order: `{inv.get('customer_order') or '—'}`")
                    st.write(f"CC Prefix: `{inv.get('cc_prefix') or '—'}`")
                    st.write(f"Product Code: `{inv.get('product_code') or '—'}`")
                    if inv.get("is_six"):
                        st.info("⚡ Type-6 invoice — vendor exception")
                    if inv.get("error"):
                        st.error(f"Error: {inv['error']}")
                    if inv.get("ocr_used"):
                        st.info("🔍 Text extracted via OCR (scanned PDF)")

                with c2:
                    st.markdown("**🏷️ Vendor / Cost Centre**")
                    if inv["is_six"]:
                        st.write(f"Vendor (fixed): `{VENDOR_EXCEPCION}`")
                        resolved_vendor[idx] = VENDOR_EXCEPCION
                        if inv["cc_auto"]:
                            st.success(f"CC: `{inv['cc_auto']}`")
                            resolved_cc[idx] = inv["cc_auto"]
                        else:
                            st.warning("CC prefix not detected — select manually")
                            cc_opts = sorted(set(r["cc"] for r in st.session_state.proveedores))
                            sel_cc = st.selectbox("Select CC:", cc_opts, key=f"cc6_{idx}")
                            resolved_cc[idx] = sel_cc
                    elif inv["vendor_auto"] and inv["cc_auto"]:
                        st.success(f"Vendor: `{inv['vendor_auto']}`")
                        st.success(f"CC: `{inv['cc_auto']}`")
                        resolved_vendor[idx] = inv["vendor_auto"]
                        resolved_cc[idx]     = inv["cc_auto"]
                    else:
                        st.warning(f"Prefix `{inv.get('cc_prefix')}` not found")
                        all_opts = sorted(set(r["cc"] for r in st.session_state.proveedores))
                        sel_cc = st.selectbox("Manual CC:", all_opts, key=f"ccman_{idx}")
                        sel_vendor = next(
                            (r["vendor"] for r in st.session_state.proveedores if r["cc"] == sel_cc),
                            "UNKNOWN"
                        )
                        resolved_cc[idx]     = sel_cc
                        resolved_vendor[idx] = sel_vendor

                with c3:
                    st.markdown("**📊 GL Account**")
                    if inv.get("gl_auto"):
                        st.success(f"GL: `{inv['gl_auto']}`")
                        resolved_gl[idx] = inv["gl_auto"]
                    else:
                        st.warning("GL not detected automatically")
                        gl_opts = sorted(set(r["gl"] for r in st.session_state.gl_codes))
                        sel_gl = st.selectbox("Manual GL:", gl_opts, key=f"glman_{idx}")
                        resolved_gl[idx] = sel_gl

                cc_prev   = resolved_cc.get(idx, "??")
                gl_prev   = resolved_gl.get(idx, "??")
                vd_prev   = resolved_vendor.get(idx, "??")
                usr_prev  = current_user or "???"
                date_prev = coding_date.strftime("%d/%m/%Y")
                st.markdown(f"""
                <div style='margin-top:10px'>
                <p style='margin-bottom:4px; color:gray; font-size:12px'>👁️ Stamp preview:</p>
                <div class='stamp-preview'>
                POSTED BY: {usr_prev}<br>
                VENDOR: {vd_prev}<br>
                CC: {cc_prev}&nbsp;&nbsp;|&nbsp;&nbsp;GL: {gl_prev}<br>
                DATE: {date_prev}
                </div></div>
                """, unsafe_allow_html=True)

        st.divider()
        col_btn, col_info = st.columns([1, 3])
        with col_btn:
            do_process = st.button(
                "🚀 Code Invoices",
                type="primary",
                use_container_width=True,
                disabled=not bool(current_user),
            )
        with col_info:
            if not current_user:
                st.warning("⚠️ Select a responsible user (Posted By) in the sidebar before processing.")

        if do_process and current_user:
            progress = st.progress(0, text="Starting…")
            errors = []
            for idx, inv in enumerate(invoices_ui):
                fname  = inv["filename"]
                progress.progress((idx + 1) / len(invoices_ui), text=f"Coding {fname}…")
                cc     = resolved_cc.get(idx, "???")
                vendor = resolved_vendor.get(idx, "???")
                gl     = resolved_gl.get(idx, "???")
                try:
                    stamped = process_one(inv["raw_bytes"], current_user, vendor, cc, gl, coding_date)
                    st.session_state.processed.append({
                        "filename":       fname,
                        "original_bytes": inv["raw_bytes"],
                        "pdf_bytes":      stamped,
                        "invoice_no":     inv.get("invoice_no"),
                        "vendor":         vendor,
                        "cc":             cc,
                        "gl":             gl,
                        "user":           current_user,
                        "date":           coding_date.strftime("%d/%m/%Y"),
                        "date_obj":       coding_date,
                        "ts":             datetime.now().strftime("%Y-%m-%d %H:%M"),
                    })
                except Exception as e:
                    errors.append(f"{fname}: {e}")
            progress.progress(1.0, text="✅ Done")
            if errors:
                for err in errors:
                    st.error(err)
            else:
                st.success(f"🎉 **{len(invoices_ui)} invoice(s)** coded successfully.")
                st.balloons()

    # ── Results section (always visible when there are coded invoices) ────────
    if st.session_state.processed:
        n = len(st.session_state.processed)
        st.session_state.setdefault("coding_dl_selected", None)
        st.divider()
        col_hdr, col_zip, col_del = st.columns([3, 2, 1])
        with col_hdr:
            st.subheader(f"📋 Coded Invoices — {n} file(s)")
        with col_zip:
            # Built on demand instead of on every rerun — embedding the full
            # ZIP's bytes on every screen update (every click anywhere on the
            # page) is what stalls the browser on large batches.
            _coding_zip_sig = tuple(item["filename"] for item in st.session_state.processed)
            if st.session_state.get("coding_zip_ready_sig") == _coding_zip_sig:
                zip_all = _get_processed_zip()
                st.download_button(
                    f"⬇️ Download ZIP ({n}) — {len(zip_all) / 1_048_576:.1f} MB",
                    data=zip_all,
                    file_name=f"coded_invoices_{date.today().strftime('%Y%m%d')}.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True,
                    key="coding_zip_dl_ready",
                )
            else:
                if st.button("📦 Prepare ZIP", use_container_width=True, type="primary",
                             help="Builds the ZIP only when you ask for it, instead of "
                                  "on every screen update — avoids the browser stalling "
                                  "on large batches."):
                    st.session_state.coding_zip_ready_sig = _coding_zip_sig
                    st.rerun()
        with col_del:
            if st.button("🗑️ Delete all", use_container_width=True):
                st.session_state.processed = []
                st.session_state.coding_dl_selected = None
                st.rerun()

        sel = st.session_state.coding_dl_selected
        if sel is not None and sel < len(st.session_state.processed):
            item = st.session_state.processed[sel]
            st.success(f"✅ Ready: **{item['filename']}**")
            st.download_button(
                f"⬇️ Download {item['filename']}",
                data=item["pdf_bytes"],
                file_name=item["filename"],
                mime="application/pdf",
                key="coding_dl_ready",
                type="primary",
            )

        with st.expander("📅 Modify Coding Date"):
            st.caption("Use this if the invoice could not be registered on the same day it was coded.")
            col_nd, col_sel = st.columns([1, 2])
            with col_nd:
                new_date = st.date_input("New date:", value=date.today(), key="new_date_picker")
            with col_sel:
                inv_labels = [f"{item['filename']}  ({item['date']})" for item in st.session_state.processed]
                sel_labels = st.multiselect("Select invoices to update:", inv_labels)
            if st.button("🔄 Regenerate with new date", type="primary"):
                count = 0
                for i, item in enumerate(st.session_state.processed):
                    label = f"{item['filename']}  ({item['date']})"
                    if label in sel_labels:
                        try:
                            new_stamped = process_one(
                                item["original_bytes"], item["user"],
                                item["vendor"], item["cc"], item["gl"], new_date,
                            )
                            st.session_state.processed[i]["pdf_bytes"] = new_stamped
                            st.session_state.processed[i]["date"]      = new_date.strftime("%d/%m/%Y")
                            st.session_state.processed[i]["date_obj"]  = new_date
                            count += 1
                        except Exception as e:
                            st.error(f"Error in {item['filename']}: {e}")
                if count:
                    st.success(f"✅ {count} invoice(s) regenerated with date {new_date.strftime('%d/%m/%Y')}")
                    st.rerun()

        st.divider()
        to_delete = []
        for i, item in enumerate(st.session_state.processed):
            col1, col2, col3, col4 = st.columns([4, 1.5, 1, 1])
            with col1:
                st.markdown(f"📄 **{item['filename']}**")
                st.caption(
                    f"Vendor: `{item['vendor']}` | CC: `{item['cc']}` | "
                    f"GL: `{item['gl']}` | By: **{item['user']}** | "
                    f"Date: `{item['date']}` | Coded: {item['ts']}"
                )
            with col2:
                if st.button("📥 Prepare download", key=f"dl_{i}", use_container_width=True,
                             help="Loads only this file for download, instead of every "
                                  "file in the list at once — avoids the browser stalling "
                                  "on large batches."):
                    st.session_state.coding_dl_selected = i
                    st.rerun()
            with col3:
                if st.button("🗑️", key=f"del_{i}", help="Remove from list"):
                    to_delete.append(i)
            with col4:
                st.caption(f"#{i+1}")
            st.markdown("<hr style='margin:6px 0; border-color:#eee'>", unsafe_allow_html=True)

        if to_delete:
            for i in sorted(to_delete, reverse=True):
                st.session_state.processed.pop(i)
            st.session_state.coding_dl_selected = None
            st.rerun()


# ══════════════════════════════════════════════════════════════════════════════
# TAB 3B — BOURRET CODING
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "bourretcoding":
    st.subheader("🧾 Bourret Invoice Coding")
    st.markdown(
        f"Upload Transport Bourret invoices (from the **Bourret Splitter**, or any single "
        f"invoice PDF). Vendor is always **`{BOURRET_VENDOR}`** for this carrier. Invoices "
        f"totalling exactly **${BOURRET_FIXED_TOTAL:.2f}** are coded automatically to "
        f"GL `{BOURRET_FIXED_TOTAL_GL}` / CC `{BOURRET_FIXED_TOTAL_CC}` — every other total "
        f"needs its GL and Cost Centre confirmed individually below before coding."
    )

    if "bourretcoding_upload_key" not in st.session_state:
        st.session_state.bourretcoding_upload_key = 0

    col_up, col_clear = st.columns([5, 1])
    with col_up:
        bourretcoding_uploads = st.file_uploader(
            "Drag or select one or more Bourret invoice PDFs",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"bourretcoding_uploader_{st.session_state.bourretcoding_upload_key}",
        )
    with col_clear:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🗑️ Clear", use_container_width=True, key="bourretcoding_clear"):
            st.session_state.bourretcoding_upload_key += 1
            st.session_state.pop("_bourretcoding_ui_sig", None)
            st.session_state.pop("_bourretcoding_ui_cache", None)
            st.session_state.pop("bourretcoding_last_batch", None)
            st.rerun()

    if not bourretcoding_uploads:
        st.session_state.pop("_bourretcoding_ui_sig", None)
        st.session_state.pop("_bourretcoding_ui_cache", None)
        st.info("📂 Upload Transport Bourret invoices to get started.")
    else:
        # Re-parse PDFs only when the uploaded file set actually changes,
        # not on every widget rerun — same pattern as Atlantic Coding.
        _bsig = tuple((f.name, f.size) for f in bourretcoding_uploads)
        if _bsig != st.session_state.get("_bourretcoding_ui_sig"):
            _bui = []
            for f in bourretcoding_uploads:
                raw = f.read()
                item = {"filename": f.name, "raw_bytes": raw}
                if _already_coded(raw):
                    item["error"] = ("already has a coding stamp — skip and re-upload "
                                      "the original, uncoded invoice")
                else:
                    total = _bourret_extract_total(raw)
                    item["total"] = total
                    if total is not None and abs(total - BOURRET_FIXED_TOTAL) < 0.005:
                        item["gl_auto"] = BOURRET_FIXED_TOTAL_GL
                        item["cc_auto"] = BOURRET_FIXED_TOTAL_CC
                    else:
                        item["gl_auto"] = None
                        item["cc_auto"] = None
                _bui.append(item)
            st.session_state["_bourretcoding_ui_cache"] = _bui
            st.session_state["_bourretcoding_ui_sig"]   = _bsig
        bourretcoding_ui = st.session_state["_bourretcoding_ui_cache"]

        resolved_gl = {}
        resolved_cc = {}

        n_err  = sum(1 for inv in bourretcoding_ui if inv.get("error"))
        n_auto = sum(1 for inv in bourretcoding_ui
                     if not inv.get("error") and inv.get("gl_auto") and inv.get("cc_auto"))
        n_review = len(bourretcoding_ui) - n_err - n_auto

        if n_auto:
            st.success(f"✅ {n_auto} invoice(s) at ${BOURRET_FIXED_TOTAL:.2f} — "
                       f"auto-coded to GL {BOURRET_FIXED_TOTAL_GL} / CC {BOURRET_FIXED_TOTAL_CC}.")
        if n_review:
            st.warning(f"⚠️ {n_review} invoice(s) need GL/CC confirmed manually — review below.")
        if n_err:
            st.error(f"❌ {n_err} invoice(s) already coded — skipped, see below.")

        for idx, inv in enumerate(bourretcoding_ui):
            if inv.get("error"):
                with st.expander(f"❌  {inv['filename']}", expanded=True):
                    st.error(inv["error"])
                continue

            auto_coded = bool(inv.get("gl_auto") and inv.get("cc_auto"))
            if auto_coded:
                resolved_gl[idx] = inv["gl_auto"]
                resolved_cc[idx] = inv["cc_auto"]
                continue

            with st.expander(f"⚠️  {inv['filename']}", expanded=True):
                c1, c2, c3 = st.columns([1, 1, 1])
                with c1:
                    total_str = f"${inv['total']:.2f}" if inv.get("total") is not None else "— (not detected)"
                    st.markdown("**💲 Total**")
                    st.write(f"`{total_str}`")
                with c2:
                    st.markdown("**📊 GL**")
                    sel_gl = st.selectbox("GL:", BOURRET_GL_OPTIONS, key=f"bourret_gl_{idx}",
                                           label_visibility="collapsed")
                    resolved_gl[idx] = sel_gl
                with c3:
                    st.markdown("**🏷️ Cost Centre**")
                    sel_cc = st.selectbox("CC:", BOURRET_CC_OPTIONS, key=f"bourret_cc_{idx}",
                                           label_visibility="collapsed")
                    resolved_cc[idx] = sel_cc

                usr_prev  = current_user or "???"
                date_prev = coding_date.strftime("%d/%m/%Y")
                st.markdown(f"""
                <div style='margin-top:10px'>
                <p style='margin-bottom:4px; color:gray; font-size:12px'>👁️ Stamp preview:</p>
                <div class='stamp-preview'>
                POSTED BY: {usr_prev}<br>
                VENDOR: {BOURRET_VENDOR}<br>
                CC: {resolved_cc[idx]}&nbsp;&nbsp;|&nbsp;&nbsp;GL: {resolved_gl[idx]}<br>
                DATE: {date_prev}
                </div></div>
                """, unsafe_allow_html=True)

        st.divider()
        col_btn, col_info = st.columns([1, 3])
        with col_btn:
            do_process_bourret = st.button(
                "🚀 Code Invoices",
                type="primary",
                use_container_width=True,
                disabled=not bool(current_user),
                key="bourretcoding_process_btn",
            )
        with col_info:
            if not current_user:
                st.warning("⚠️ Select a responsible user (Posted By) in the sidebar before processing.")

        if do_process_bourret and current_user:
            progress = st.progress(0, text="Starting…")
            errors = []
            newly_coded = []
            for idx, inv in enumerate(bourretcoding_ui):
                if inv.get("error"):
                    errors.append(f"{inv['filename']}: {inv['error']}")
                    continue
                progress.progress((idx + 1) / len(bourretcoding_ui), text=f"Coding {inv['filename']}…")
                gl = resolved_gl.get(idx, "???")
                cc = resolved_cc.get(idx, "???")
                try:
                    stamped = process_one(inv["raw_bytes"], current_user, BOURRET_VENDOR, cc, gl,
                                           coding_date, geometry=BOURRET_STAMP_GEOMETRY)
                    item = {
                        "filename":       inv["filename"],
                        "original_bytes": inv["raw_bytes"],
                        "pdf_bytes":      stamped,
                        "invoice_no":     None,
                        "vendor":         BOURRET_VENDOR,
                        "cc":             cc,
                        "gl":             gl,
                        "user":           current_user,
                        "date":           coding_date.strftime("%d/%m/%Y"),
                        "date_obj":       coding_date,
                        "ts":             datetime.now().strftime("%Y-%m-%d %H:%M"),
                    }
                    st.session_state.processed.append(item)
                    newly_coded.append(item)
                except Exception as e:
                    errors.append(f"{inv['filename']}: {e}")
            progress.progress(1.0, text="✅ Done")
            st.session_state["bourretcoding_last_batch"] = newly_coded
            if errors:
                for err in errors:
                    st.error(err)
            if newly_coded:
                st.success(f"🎉 **{len(newly_coded)} invoice(s)** coded successfully.")
                st.balloons()

    # ── Results / download section for the most recently coded batch ──────────
    last_batch = st.session_state.get("bourretcoding_last_batch")
    if last_batch:
        st.divider()
        n = len(last_batch)
        col_hdr, col_zip = st.columns([3, 2])
        with col_hdr:
            st.subheader(f"📋 Coded Invoices — {n} file(s)")
        with col_zip:
            # Built (and cached) on demand instead of on every rerun — embedding
            # or rebuilding the full ZIP on every screen update is what stalls
            # the browser on large batches.
            _bzip_sig = tuple(item["filename"] for item in last_batch)
            if st.session_state.get("bourretcoding_zip_sig") == _bzip_sig:
                zip_bytes = st.session_state["bourretcoding_zip_bytes"]
                st.download_button(
                    f"⬇️ Download ZIP ({n}) — {len(zip_bytes) / 1_048_576:.1f} MB",
                    data=zip_bytes,
                    file_name=f"bourret_coded_{date.today().strftime('%Y%m%d')}.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True,
                    key="bourretcoding_zip_dl_ready",
                )
            else:
                if st.button("📦 Prepare ZIP", use_container_width=True, type="primary",
                             key="bourretcoding_zip_prepare",
                             help="Builds the ZIP only when you ask for it — avoids "
                                  "the browser stalling on large batches."):
                    st.session_state["bourretcoding_zip_bytes"] = make_zip(last_batch)
                    st.session_state["bourretcoding_zip_sig"]   = _bzip_sig
                    st.rerun()

        sel = st.session_state.get("bourretcoding_dl_selected")
        if sel is not None and sel < len(last_batch):
            item = last_batch[sel]
            st.success(f"✅ Ready: **{item['filename']}**")
            st.download_button(
                f"⬇️ Download {item['filename']}",
                data=item["pdf_bytes"],
                file_name=item["filename"],
                mime="application/pdf",
                key="bourretcoding_dl_ready",
                type="primary",
            )

        st.divider()
        for i, item in enumerate(last_batch):
            col1, col2 = st.columns([5, 1])
            with col1:
                st.markdown(
                    f"📄 **{item['filename']}**&nbsp;&nbsp;|&nbsp;&nbsp;"
                    f"CC: <code>{item['cc']}</code> &nbsp; GL: <code>{item['gl']}</code>",
                    unsafe_allow_html=True,
                )
            with col2:
                if st.button("📥", key=f"bourretcoding_dl_{i}", use_container_width=True,
                             help="Prepare this file's download"):
                    st.session_state.bourretcoding_dl_selected = i
                    st.rerun()


# ══════════════════════════════════════════════════════════════════════════════
# TAB 3C — PRODEN CODING
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "prodencoding":
    st.subheader("📑 Proden Invoice Coding")
    st.markdown(
        f"Upload Les Entreprises Proden invoices. Vendor is always **`{PRODEN_VENDOR}`** and "
        f"Cost Centre is always **`{PRODEN_CC}`** for this supplier — pick the **GL** for the "
        f"whole batch and code them all at once:\n"
        f"- **GL 300009** — stamps the invoice's subtotal (read from the PDF) as `AMOUNT`.\n"
        f"- **GL 300016** — stamps a `BACKUP` reference instead, taken from the invoice "
        f"filename (the part after \" - \", e.g. `... - MLIN1532994.pdf`), together with the "
        f"same subtotal."
    )

    if "prodencoding_upload_key" not in st.session_state:
        st.session_state.prodencoding_upload_key = 0

    batch_gl = st.selectbox("GL (applies to the whole batch)", PRODEN_GL_OPTIONS,
                             key="prodencoding_batch_gl")

    col_up, col_clear = st.columns([5, 1])
    with col_up:
        prodencoding_uploads = st.file_uploader(
            "Drag or select one or more Proden invoice PDFs",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"prodencoding_uploader_{st.session_state.prodencoding_upload_key}",
        )
    with col_clear:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🗑️ Clear", use_container_width=True, key="prodencoding_clear"):
            st.session_state.prodencoding_upload_key += 1
            st.session_state.pop("_prodencoding_sig", None)
            st.session_state.pop("prodencoding_last_batch", None)
            st.rerun()

    if prodencoding_uploads:
        do_process_proden = st.button(
            "🚀 Code Invoices",
            type="primary",
            use_container_width=True,
            disabled=not bool(current_user),
            key="prodencoding_process_btn",
        )
        if not current_user:
            st.warning("⚠️ Select a responsible user (Posted By) in the sidebar before processing.")

        if do_process_proden and current_user:
            # Cache raw bytes by upload signature so re-reading only happens
            # when the file set actually changes, not on every widget rerun.
            _sig = tuple((f.name, f.size) for f in prodencoding_uploads)
            if _sig != st.session_state.get("_prodencoding_sig"):
                st.session_state["_prodencoding_raw"] = {
                    f.name: f.read() for f in prodencoding_uploads
                }
                st.session_state["_prodencoding_sig"] = _sig
            raw_bytes_map = st.session_state["_prodencoding_raw"]

            period = _proden_fiscal_period(coding_date)
            progress = st.progress(0, text="Starting…")
            errors = []
            warnings = []
            newly_coded = []
            for idx, f in enumerate(prodencoding_uploads):
                progress.progress((idx + 1) / len(prodencoding_uploads), text=f"Coding {f.name}…")
                try:
                    raw = raw_bytes_map[f.name]
                    if _already_coded(raw):
                        errors.append(f"{f.name}: already has a coding stamp — skipped to avoid "
                                      f"double-stamping (re-upload the original, uncoded invoice)")
                        continue
                    subtotal, subtotal_via_ocr = _proden_extract_subtotal(raw)
                    amount_str = f"${subtotal:.0f}" if subtotal is not None else "??"
                    if subtotal is None:
                        warnings.append(f"{f.name}: subtotal not found in PDF — using '??'")
                    elif subtotal_via_ocr:
                        warnings.append(f"{f.name}: 📷 subtotal read via OCR (no text layer) — please double-check")

                    lines = [
                        f"POSTED BY: {current_user}",
                        f"VENDOR: {PRODEN_VENDOR}",
                        f"CC: {PRODEN_CC}  |  GL: {batch_gl}",
                        f"PERIOD: {period}",
                    ]
                    if batch_gl == "300016":
                        backup_code = _proden_extract_backup_code(f.name)
                        if not backup_code:
                            warnings.append(f"{f.name}: no backup code found in filename — using '??'")
                        lines.append(f"BACKUP: {backup_code or '??'} - {amount_str}")
                    else:
                        lines.append(f"AMOUNT: {amount_str}")

                    stamped = process_one(raw, current_user, PRODEN_VENDOR, PRODEN_CC, batch_gl,
                                           coding_date, geometry=PRODEN_STAMP_GEOMETRY,
                                           lines_override=lines)
                    item = {
                        "filename":       f.name,
                        "original_bytes": raw,
                        "pdf_bytes":      stamped,
                        "invoice_no":     None,
                        "vendor":         PRODEN_VENDOR,
                        "cc":             PRODEN_CC,
                        "gl":             batch_gl,
                        "user":           current_user,
                        "date":           coding_date.strftime("%d/%m/%Y"),
                        "date_obj":       coding_date,
                        "ts":             datetime.now().strftime("%Y-%m-%d %H:%M"),
                    }
                    st.session_state.processed.append(item)
                    newly_coded.append(item)
                except Exception as e:
                    errors.append(f"{f.name}: {e}")
            progress.progress(1.0, text="✅ Done")
            st.session_state["prodencoding_last_batch"] = newly_coded
            if errors:
                for err in errors:
                    st.error(err)
            if warnings:
                for w in warnings:
                    st.warning(f"⚠️ {w}")
            if newly_coded:
                st.success(f"🎉 **{len(newly_coded)} invoice(s)** coded successfully.")
                st.balloons()

    else:
        st.session_state.pop("_prodencoding_sig", None)
        st.info("📂 Upload Les Entreprises Proden invoices to get started.")

    # ── Results / download section for the most recently coded batch ──────────
    last_batch = st.session_state.get("prodencoding_last_batch")
    if last_batch:
        st.divider()
        n = len(last_batch)
        col_hdr, col_zip = st.columns([3, 2])
        with col_hdr:
            st.subheader(f"📋 Coded Invoices — {n} file(s)")
        with col_zip:
            # Built (and cached) on demand instead of on every rerun — embedding
            # or rebuilding the full ZIP on every screen update is what stalls
            # the browser on large batches.
            _pzip_sig = tuple(item["filename"] for item in last_batch)
            if st.session_state.get("prodencoding_zip_sig") == _pzip_sig:
                zip_bytes = st.session_state["prodencoding_zip_bytes"]
                st.download_button(
                    f"⬇️ Download ZIP ({n}) — {len(zip_bytes) / 1_048_576:.1f} MB",
                    data=zip_bytes,
                    file_name=f"proden_coded_{date.today().strftime('%Y%m%d')}.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True,
                    key="prodencoding_zip_dl_ready",
                )
            else:
                if st.button("📦 Prepare ZIP", use_container_width=True, type="primary",
                             key="prodencoding_zip_prepare",
                             help="Builds the ZIP only when you ask for it — avoids "
                                  "the browser stalling on large batches."):
                    st.session_state["prodencoding_zip_bytes"] = make_zip(last_batch)
                    st.session_state["prodencoding_zip_sig"]   = _pzip_sig
                    st.rerun()

        sel = st.session_state.get("prodencoding_dl_selected")
        if sel is not None and sel < len(last_batch):
            item = last_batch[sel]
            st.success(f"✅ Ready: **{item['filename']}**")
            st.download_button(
                f"⬇️ Download {item['filename']}",
                data=item["pdf_bytes"],
                file_name=item["filename"],
                mime="application/pdf",
                key="prodencoding_dl_ready",
                type="primary",
            )

        st.divider()
        for i, item in enumerate(last_batch):
            col1, col2 = st.columns([5, 1])
            with col1:
                st.markdown(
                    f"📄 **{item['filename']}**&nbsp;&nbsp;|&nbsp;&nbsp;GL: <code>{item['gl']}</code>",
                    unsafe_allow_html=True,
                )
            with col2:
                if st.button("📥", key=f"prodencoding_dl_{i}", use_container_width=True,
                             help="Prepare this file's download"):
                    st.session_state.prodencoding_dl_selected = i
                    st.rerun()


# ══════════════════════════════════════════════════════════════════════════════
# TAB 4 — COURU CODE
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "couru":
    st.subheader("📊 Couru Code — Invoice Report")
    st.markdown(
        "Upload invoice PDFs to extract key data and download an Excel report "
        "with invoice number, date, GL account, cost centre, and subtotal before taxes."
    )

    if "couru_upload_key" not in st.session_state:
        st.session_state.couru_upload_key = 0

    col_up, col_clear = st.columns([5, 1])
    with col_up:
        couru_files = st.file_uploader(
            "Drag or select one or more invoice PDFs",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"couru_uploader_{st.session_state.couru_upload_key}",
        )
    with col_clear:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🗑️ Clear", use_container_width=True, key="couru_clear"):
            st.session_state.couru_upload_key += 1
            st.session_state.pop("couru_results", None)
            st.rerun()

    if not couru_files:
        st.info("📂 Upload invoice PDFs to get started.")
    else:
        st.success(f"✅ **{len(couru_files)} file(s)** loaded")

        if st.button("📊 Generate Excel Report", type="primary", key="couru_run"):
            couru_data = []
            prog = st.progress(0, text="Extracting…")
            for fi, f in enumerate(couru_files):
                prog.progress((fi + 1) / len(couru_files), text=f"Processing {f.name}…")
                raw = f.read()
                d = extract_couru_data(raw, f.name)
                couru_data.append({
                    "Invoice No": d["invoice_no"] or "—",
                    "Date":       d["date"]       or "—",
                    "GL":         d["gl"]         or "—",
                    "CC":         d["cc"]         or "—",
                    "Subtotal":   d["subtotal"]   or "—",
                    "Error":      d["error"]      or "",
                })
            prog.progress(1.0, text="✅ Done")
            st.session_state["couru_results"] = couru_data

        if st.session_state.get("couru_results"):
            rows = st.session_state["couru_results"]
            df = pd.DataFrame(rows)

            n_ok   = sum(1 for r in rows if not r["Error"] and r["Invoice No"] != "—")
            n_warn = sum(1 for r in rows if r["Error"] or r["GL"] == "—" or r["CC"] == "—")

            c1, c2, c3 = st.columns(3)
            with c1:
                st.markdown(
                    f"<div class='stat-box'><div class='stat-num blue'>{len(rows)}</div>"
                    f"<div class='stat-lbl'>Invoices processed</div></div>",
                    unsafe_allow_html=True,
                )
            with c2:
                st.markdown(
                    f"<div class='stat-box'><div class='stat-num green'>{n_ok}</div>"
                    f"<div class='stat-lbl'>Complete</div></div>",
                    unsafe_allow_html=True,
                )
            with c3:
                st.markdown(
                    f"<div class='stat-box'><div class='stat-num amber'>{n_warn}</div>"
                    f"<div class='stat-lbl'>Need review</div></div>",
                    unsafe_allow_html=True,
                )

            st.markdown("<br>", unsafe_allow_html=True)
            st.dataframe(df, use_container_width=True, hide_index=True)

            buf = BytesIO()
            display_df = df.drop(columns=["Error"]) if all(r == "" for r in df["Error"]) else df
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                display_df.to_excel(writer, index=False)
            buf.seek(0)
            st.download_button(
                f"⬇️ Download Excel ({len(rows)} invoices)",
                data=buf.read(),
                file_name=f"couru_report_{date.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )


# ─────────────────────────────────────────────────────────────────────────────
# ── AP AUDIT — MULTI-SUPPLIER HELPERS ─────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────
# Atlantic invoices carry their own coding rule (CC/GL derived from the
# invoice's prefix / product code), so the audit re-derives the "expected"
# values independently and checks them against what was actually posted.
# Bourret and Proden don't work that way — their GL/CC is whatever the user
# picked when running Bourret/Proden Coding, with no independent rule to
# re-derive it from. The only record of "what was supposed to be coded" is
# the red stamp already printed on the invoice, so for these two suppliers
# the audit reads that back instead.

def _detect_invoice_kind(text: str) -> str:
    """Classify an uploaded invoice's format from its page-1 text so the
    audit can pick the right field-extraction strategy. Defaults to
    'atlantic' — the original, still most common, format."""
    upper = text.upper()
    if "TRANSPORT BOURRET" in upper:
        return "bourret"
    if "PRODEN" in upper:
        return "proden"
    return "atlantic"


def _parse_coding_stamp(pdf_bytes: bytes) -> dict:
    """
    Reads the red coding stamp's VENDOR / CC / GL fields back off an
    already-coded invoice PDF. Works regardless of which module produced the
    stamp (Invoice Coding, Bourret Coding, Proden Coding) since they all
    share the same "VENDOR: x" / "CC: x  |  GL: x" label text.
    """
    with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
        text = pdf.pages[0].extract_text() or ""
    result = {"vendor": None, "cc": None, "gl": None}
    m = re.search(r"VENDOR:\s*(\S+)", text)
    if m:
        result["vendor"] = m.group(1)
    m = re.search(r"CC:\s*(\S+)\s*\|\s*GL:\s*(\S+)", text)
    if m:
        result["cc"], result["gl"] = m.group(1), m.group(2)
    return result


# ══════════════════════════════════════════════════════════════════════════════
# TAB 5 — AP AUDIT VALIDATION
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "audit":
    st.subheader("🔍 AP Audit Validation")
    st.markdown(
        "Cross-reference invoice PDFs against the **A/P Voucher Audit Listing** "
        "to verify invoice number, date, payment date, cost centre, vendor, and GL "
        "before the session is permanently posted.\n\n"
        "Works across suppliers automatically: Atlantic invoices are detected "
        "and validated against their own coding rules as before; **Bourret** and "
        "**Proden** invoices are detected too, but since their GL/CC come from what "
        "you chose in Bourret/Proden Coding rather than the invoice itself, those "
        "are validated against the coding stamp already printed on the invoice — "
        "so upload the **already-coded** PDFs for these two suppliers."
    )

    col_inv_up, col_rpt_up = st.columns(2)
    with col_inv_up:
        st.markdown("**📄 Invoice PDFs**")
        audit_inv_files = st.file_uploader(
            "Upload invoices",
            type=["pdf"],
            accept_multiple_files=True,
            key="audit_inv_upload",
            label_visibility="collapsed",
        )
        if audit_inv_files:
            st.caption(f"{len(audit_inv_files)} invoice(s) loaded")

    with col_rpt_up:
        st.markdown("**📋 A/P Voucher Audit Listing (PDF)**")
        audit_report_file = st.file_uploader(
            "Upload audit report",
            type=["pdf"],
            accept_multiple_files=False,
            key="audit_report_upload",
            label_visibility="collapsed",
        )
        if audit_report_file:
            st.caption(f"Report: **{audit_report_file.name}**")

    col_run_a, col_clr_a, _ = st.columns([2, 2, 5])
    with col_run_a:
        run_audit = st.button(
            "🔍 Run Validation",
            type="primary",
            use_container_width=True,
            disabled=not (audit_inv_files and audit_report_file),
        )
    with col_clr_a:
        if st.button("🗑️ Clear results", use_container_width=True, key="audit_clear"):
            st.session_state["audit_results"]    = None
            st.session_state["audit_data_count"] = 0
            st.session_state["audit_unmatched"]  = None
            st.rerun()

    if run_audit and audit_inv_files and audit_report_file:
        audit_data, _audit_session_no = parse_audit_report(audit_report_file.read())
        st.session_state["audit_data_count"] = len(audit_data)

        if not audit_data:
            st.warning(
                "⚠️ No records could be parsed from the audit report PDF. "
                "Please verify the file is the correct A/P Voucher Audit Listing."
            )
        else:
            def _cmp(a, b):
                if a is None or b is None:
                    return None
                if isinstance(a, date) and isinstance(b, date):
                    return a == b
                return str(a).strip().upper() == str(b).strip().upper()

            def _cmp_amt(a, b, tol=0.005):
                """Compare two floats with tolerance; None on either side → None.
                Amounts should match to the cent — a real 1-cent discrepancy
                (rounding, a manual correction at posting time, etc.) is
                exactly what this check is meant to catch, so the tolerance
                only absorbs floating-point noise, not real differences."""
                if a is None or b is None:
                    return None
                try:
                    return abs(float(a) - float(b)) <= tol
                except (TypeError, ValueError):
                    return None

            val_results = []
            matched_invoice_nos = set()
            prog = st.progress(0, text="Validating invoices…")
            for fi, f in enumerate(audit_inv_files):
                prog.progress((fi + 1) / len(audit_inv_files), text=f"Processing {f.name}…")
                raw = f.read()

                # Peek at page 1 to classify the invoice format. A short peek
                # usually means there's no real invoice text on the page —
                # either it's scanned, or (for an already-coded invoice whose
                # body has no text layer at all) all pdfplumber found was our
                # own stamp. Either way, OCR recovers the invoice content the
                # plain text is missing, so it's tried whenever the peek is
                # too short to be a real invoice page rather than only when
                # it's completely empty.
                with pdfplumber.open(BytesIO(raw)) as _pdf:
                    peek_text = _pdf.pages[0].extract_text() or ""
                if len(peek_text.strip()) < 200 and OCR_AVAILABLE:
                    ocr_text = _ocr_page1_best(raw)
                    if len(ocr_text.strip()) > len(peek_text.strip()):
                        peek_text = ocr_text
                kind = _detect_invoice_kind(peek_text)

                if kind == "bourret":
                    # Bourret's GL/CC aren't derived from the invoice itself —
                    # they're whatever was chosen in Bourret Coding, so the
                    # "expected" values are read back from that coding stamp.
                    lines      = [ln.strip() for ln in peek_text.splitlines() if ln.strip()]
                    invoice_no, _pod = _bourret_extract_ids(lines)
                    inv_date   = _bourret_extract_invoice_date(lines)
                    exp_due    = _bourret_due_date(inv_date)
                    inv_net    = None
                    inv_taxes  = None
                    inv_total  = _bourret_extract_total(raw)
                    stamp      = _parse_coding_stamp(raw)
                    vendor_ext, cc_ext, gl_ext = stamp["vendor"], stamp["cc"], stamp["gl"]

                elif kind == "proden":
                    # Same reasoning as Bourret — GL/CC come from Proden Coding,
                    # not from the invoice, so read them back from the stamp.
                    fields     = _proden_parse_fields_from_text(peek_text)
                    invoice_no = fields["invoice_no"]
                    inv_date   = fields["invoice_date"]
                    exp_due    = _proden_due_date(inv_date)
                    inv_net    = None
                    inv_taxes  = None
                    inv_total  = fields["total"]
                    stamp      = _parse_coding_stamp(raw)
                    vendor_ext, cc_ext, gl_ext = stamp["vendor"], stamp["cc"], stamp["gl"]

                else:
                    inv_data   = extract_invoice_data(raw, f.name)
                    invoice_no = inv_data.get("invoice_no")
                    inv_date   = extract_invoice_date(raw)
                    exp_due    = calc_due_date(inv_date)

                    # Amounts from invoice PDF
                    amts = extract_invoice_amounts(raw)
                    inv_net   = float(amts["net"])   if amts["net"]   else None
                    inv_taxes = amts["taxes"]  # already float or None
                    inv_total = float(amts["total"]) if amts["total"] else None
                    # If total not found, compute it
                    if inv_total is None and inv_net is not None and inv_taxes is not None:
                        inv_total = round(inv_net + inv_taxes, 2)

                    cc_prefix = inv_data.get("cc_prefix")
                    if inv_data.get("is_six"):
                        vendor_ext = VENDOR_EXCEPCION
                        _, cc_ext  = get_vendor_cc(cc_prefix) if cc_prefix else (None, None)
                    else:
                        vendor_ext, cc_ext = get_vendor_cc(cc_prefix) if cc_prefix else (None, None)
                    gl_ext = get_gl(inv_data.get("product_code"))

                audit_rec    = audit_data.get(invoice_no) if invoice_no else None
                if audit_rec is not None:
                    matched_invoice_nos.add(invoice_no)
                aud          = audit_rec or {}
                voucher_aud  = aud.get("voucher")
                inv_date_aud = aud.get("invoice_date")
                due_date_aud = aud.get("due_date")
                cc_aud       = aud.get("cc")
                vendor_aud   = aud.get("vendor")
                gl_aud       = aud.get("gl")
                aud_total    = aud.get("total")  # float or None (largest amount in audit row)

                total_ok = _cmp_amt(inv_total, aud_total)

                val_results.append({
                    "filename":     f.name,
                    "kind":         kind,
                    "invoice_no":   invoice_no or "—",
                    "found":        audit_rec is not None,
                    # From invoice PDF
                    "inv_date":     inv_date,
                    "exp_due":      exp_due,
                    "cc_ext":       cc_ext,
                    "vendor_ext":   vendor_ext,
                    "gl_ext":       gl_ext,
                    "inv_net":      inv_net,
                    "inv_taxes":    inv_taxes,
                    "inv_total":    inv_total,
                    # From audit report
                    "voucher_aud":  voucher_aud,
                    "inv_date_aud": inv_date_aud,
                    "due_date_aud": due_date_aud,
                    "cc_aud":       cc_aud,
                    "vendor_aud":   vendor_aud,
                    "gl_aud":       gl_aud,
                    "aud_total":    aud_total,
                    # Validation flags
                    "inv_date_ok":  _cmp(inv_date, inv_date_aud),
                    "due_date_ok":  _cmp(exp_due, due_date_aud),
                    "cc_ok":        _cmp(cc_ext, cc_aud),
                    "vendor_ok":    _cmp(vendor_ext, vendor_aud),
                    "gl_ok":        _cmp(gl_ext, gl_aud),
                    "total_ok":     total_ok,
                })

            prog.progress(1.0, text="✅ Validation complete")
            st.session_state["audit_results"] = val_results
            # Audit-report records no uploaded invoice ever matched — these are
            # registered in the system but couldn't be checked against a PDF
            # at all (as opposed to a row above, which did have a PDF but
            # failed one of the field comparisons).
            st.session_state["audit_unmatched"] = [
                {"invoice_no": inv_no, **rec}
                for inv_no, rec in audit_data.items()
                if inv_no not in matched_invoice_nos
            ]
            st.rerun()

    # ── Results ────────────────────────────────────────────────────────────────
    if st.session_state.get("audit_results"):
        val_results  = st.session_state["audit_results"]
        audit_count  = st.session_state.get("audit_data_count", 0)

        def _icon(ok):
            if ok is None: return "❓"
            return "✅" if ok else "❌"

        def _fmt_date(d):
            return d.strftime("%d/%m/%Y") if d else "—"

        def _fmt_amt(v):
            if v is None: return "—"
            return f"{float(v):,.2f}"

        _all_flags = ["inv_date_ok", "due_date_ok", "cc_ok", "vendor_ok", "gl_ok", "total_ok"]

        n_found  = sum(1 for r in val_results if r["found"])
        n_all_ok = sum(
            1 for r in val_results
            if r["found"] and all(v is not False for v in [r[k] for k in _all_flags])
        )
        n_issues = len(val_results) - n_all_ok
        audit_unmatched = st.session_state.get("audit_unmatched") or []
        n_unmatched = len(audit_unmatched)

        st.info(f"Audit report: **{audit_count}** record(s) parsed")
        st.markdown("<br>", unsafe_allow_html=True)

        c1, c2, c3, c4, c5 = st.columns(5)
        with c1:
            st.markdown(
                f"<div class='stat-box'><div class='stat-num blue'>{len(val_results)}</div>"
                f"<div class='stat-lbl'>Invoices checked</div></div>",
                unsafe_allow_html=True,
            )
        with c2:
            col_c = "green" if n_found == len(val_results) else "amber"
            st.markdown(
                f"<div class='stat-box'><div class='stat-num {col_c}'>{n_found}</div>"
                f"<div class='stat-lbl'>Found in audit</div></div>",
                unsafe_allow_html=True,
            )
        with c3:
            st.markdown(
                f"<div class='stat-box'><div class='stat-num green'>{n_all_ok}</div>"
                f"<div class='stat-lbl'>All fields OK</div></div>",
                unsafe_allow_html=True,
            )
        with c4:
            col_c = "red" if n_issues else "green"
            st.markdown(
                f"<div class='stat-box'><div class='stat-num {col_c}'>{n_issues}</div>"
                f"<div class='stat-lbl'>Need review</div></div>",
                unsafe_allow_html=True,
            )
        with c5:
            col_c = "amber" if n_unmatched else "green"
            st.markdown(
                f"<div class='stat-box'><div class='stat-num {col_c}'>{n_unmatched}</div>"
                f"<div class='stat-lbl'>In system, no PDF</div></div>",
                unsafe_allow_html=True,
            )

        if n_issues == 0 and n_unmatched == 0:
            st.success("✅ All invoices passed validation, and every audit-report record was "
                       "matched to a PDF.")
        else:
            msg = f"⚠️ {n_issues} invoice(s) need review" if n_issues else "⚠️ All uploaded invoices passed validation"
            if n_unmatched:
                msg += f", and {n_unmatched} audit-report record(s) have no matching PDF (second Excel sheet)"
            st.warning(msg + ".")

        # ── Export to Excel ────────────────────────────────────────────────────
        st.divider()
        export_rows = []
        for r in val_results:
            needs_review = not (r["found"] and all(r[k] is not False for k in _all_flags))
            export_rows.append({
                "Validate":              "Yes" if needs_review else "No",
                "File":                  r["filename"],
                "Supplier":              r.get("kind", "atlantic").capitalize(),
                "Invoice No":            r["invoice_no"],
                "Found in Audit":        "Yes" if r["found"] else "No",
                "Voucher No":            r.get("voucher_aud") or "",
                "Inv Date (PDF)":        _fmt_date(r["inv_date"]),
                "Inv Date (Audit)":      _fmt_date(r["inv_date_aud"]),
                "Inv Date OK":           _icon(r["inv_date_ok"]),
                "Payment Date (Calc)":   _fmt_date(r["exp_due"]),
                "Payment Date (Audit)":  _fmt_date(r["due_date_aud"]),
                "Payment Date OK":       _icon(r["due_date_ok"]),
                "CC (PDF)":              r["cc_ext"]    or "",
                "CC (Audit)":            r["cc_aud"]    or "",
                "CC OK":                 _icon(r["cc_ok"]),
                "Vendor (PDF)":          r["vendor_ext"] or "",
                "Vendor (Audit)":        r["vendor_aud"] or "",
                "Vendor OK":             _icon(r["vendor_ok"]),
                "GL (PDF)":              r["gl_ext"]    or "",
                "GL (Audit)":            r["gl_aud"]    or "",
                "GL OK":                 _icon(r["gl_ok"]),
                "Net/Subtotal (PDF)":    _fmt_amt(r["inv_net"]),
                "Taxes GST+QST (PDF)":  _fmt_amt(r["inv_taxes"]),
                "Total (PDF)":          _fmt_amt(r["inv_total"]),
                "Total (Audit)":        _fmt_amt(r["aud_total"]),
                "Total OK":             _icon(r["total_ok"]),
            })
        df_exp = pd.DataFrame(export_rows)

        # Audit-report records that never matched any uploaded PDF — still
        # registered in the system, just not checkable from this batch.
        unmatched_rows = [
            {
                "Invoice No":   rec.get("invoice_no") or "",
                "Voucher No":   rec.get("voucher") or "",
                "Invoice Date": _fmt_date(rec.get("invoice_date")),
                "Payment Date": _fmt_date(rec.get("due_date")),
                "CC":           rec.get("cc") or "",
                "Vendor":       rec.get("vendor") or "",
                "GL":           rec.get("gl") or "",
                "Total":        _fmt_amt(rec.get("total")),
                "Status":       "In system — no PDF attached, not validated",
            }
            for rec in audit_unmatched
        ]
        df_unmatched = pd.DataFrame(unmatched_rows, columns=[
            "Invoice No", "Voucher No", "Invoice Date", "Payment Date",
            "CC", "Vendor", "GL", "Total", "Status",
        ])

        buf_xl = BytesIO()
        with pd.ExcelWriter(buf_xl, engine="openpyxl") as xl_writer:
            df_exp.to_excel(xl_writer, index=False, sheet_name="Validation")
            df_unmatched.to_excel(xl_writer, index=False, sheet_name="In System - No PDF")
        buf_xl.seek(0)
        st.download_button(
            "⬇️ Download Validation Report (Excel)",
            data=buf_xl.read(),
            file_name=f"ap_audit_validation_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


# ══════════════════════════════════════════════════════════════════════════════
# TAB — INVOICE SUMMARY & VOUCHER
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "invsummary":
    st.subheader("📝 Invoice Summary & Voucher")
    st.markdown(
        "Two steps for **Atlantic**, **Proden** and **Bourret** invoices, so you never "
        "have to open a PDF to key it into the system:\n\n"
        "1. **Excel Summary** — upload the coded invoices (suppliers can be mixed; each "
        "one is detected automatically) and get an Excel with vendor, invoice number, "
        "date, PO, bill of lading, unit price, net, GST, QST and total, ready to copy "
        "into the system. For Bourret the *Bill of Lading* column shows the POD number; "
        "for Proden the *PO* is the 'Bon de commande'.\n"
        "2. **Assign Voucher** — once those invoices are entered and you've exported "
        "the **A/P Voucher Audit Listing**, upload the same invoices plus that "
        "report here. Each invoice is matched by number and its voucher "
        "(`<session>-<voucher>`) is stamped on automatically, next to the coding "
        "stamp — no more writing it in by hand."
    )

    tab_summary, tab_folio = st.tabs(["📊 Excel Summary", "🏷️ Assign Voucher"])

    # ── Excel Summary ──────────────────────────────────────────────────────
    with tab_summary:
        if "invsummary_upload_key" not in st.session_state:
            st.session_state.invsummary_upload_key = 0

        col_up, col_clear = st.columns([5, 1])
        with col_up:
            summary_files = st.file_uploader(
                "Drag or select invoice PDFs (Atlantic, Proden or Bourret)",
                type=["pdf"],
                accept_multiple_files=True,
                key=f"invsummary_uploader_{st.session_state.invsummary_upload_key}",
            )
        with col_clear:
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("🗑️ Clear", use_container_width=True, key="invsummary_clear"):
                st.session_state.invsummary_upload_key += 1
                st.session_state.pop("invsummary_results", None)
                st.rerun()

        if not summary_files:
            st.info("📂 Upload invoice PDFs to get started.")
        else:
            st.success(f"✅ **{len(summary_files)} file(s)** loaded")
            if st.button("📊 Generate Excel Summary", type="primary", key="invsummary_run"):
                rows = []
                prog = st.progress(0, text="Extracting…")
                for fi, f in enumerate(summary_files):
                    prog.progress((fi + 1) / len(summary_files), text=f"Processing {f.name}…")
                    raw = f.read()
                    d = extract_invoice_summary(raw, f.name)
                    # Written as text with a literal "." decimal point (not a
                    # native Excel number) so the value pastes into the
                    # accounting system exactly as shown, regardless of the
                    # spreadsheet app's regional decimal-separator setting.
                    _amt = lambda v: f"{v:.2f}" if v is not None else "—"
                    rows.append({
                        "Vendor":     d["vendor"] or "—",
                        "Invoice No": d["invoice_no"] or "—",
                        "Date":       d["date"].strftime("%d/%m/%Y") if d["date"] else "—",
                        "Net":        _amt(d["net"]),
                        "GST":        _amt(d["gst"]),
                        "QST":        _amt(d["qst"]),
                        "Total":      _amt(d["total"]),
                        "GL":         d["gl"]  or "—",
                        "PO":         d["po"]  or "—",
                        "Bill of Lading": d["bol"] or "—",
                        "qty shipped": d["qty"] if d["qty"] is not None else "—",
                        # Text, like the amounts, so "." stays the decimal
                        # point; several distinct prices (multi-line
                        # invoices) are joined with " / ".
                        "Unit Price": " / ".join(d["unit_price"]) if d["unit_price"] else "—",
                        "Error":      d["error"] or "",
                    })
                prog.progress(1.0, text="✅ Done")
                st.session_state["invsummary_results"] = rows

            if st.session_state.get("invsummary_results"):
                rows = st.session_state["invsummary_results"]
                df = pd.DataFrame(rows)

                n_ok   = sum(1 for r in rows if not r["Error"] and r["Invoice No"] != "—"
                             and r["GL"] != "—" and r.get("Vendor", "—") != "—")
                n_warn = len(rows) - n_ok

                c1, c2, c3 = st.columns(3)
                with c1:
                    st.markdown(
                        f"<div class='stat-box'><div class='stat-num blue'>{len(rows)}</div>"
                        f"<div class='stat-lbl'>Invoices processed</div></div>",
                        unsafe_allow_html=True,
                    )
                with c2:
                    st.markdown(
                        f"<div class='stat-box'><div class='stat-num green'>{n_ok}</div>"
                        f"<div class='stat-lbl'>Complete</div></div>",
                        unsafe_allow_html=True,
                    )
                with c3:
                    col_c = "amber" if n_warn else "green"
                    st.markdown(
                        f"<div class='stat-box'><div class='stat-num {col_c}'>{n_warn}</div>"
                        f"<div class='stat-lbl'>Need review</div></div>",
                        unsafe_allow_html=True,
                    )

                st.markdown("<br>", unsafe_allow_html=True)
                st.dataframe(df, use_container_width=True, hide_index=True)

                buf = BytesIO()
                display_df = df.drop(columns=["Error"]) if all(r == "" for r in df["Error"]) else df
                with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                    display_df.to_excel(writer, index=False, sheet_name="Invoice Summary")
                buf.seek(0)
                st.download_button(
                    f"⬇️ Download Excel ({len(rows)} invoices)",
                    data=buf.read(),
                    file_name=f"invoice_summary_{date.today().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key="invsummary_dl",
                )

    # ── Assign Voucher ───────────────────────────────────────────────────────
    with tab_folio:
        st.markdown(
            "Upload the **coded invoices** (any supplier) and the **A/P Voucher "
            "Audit Listing** they were posted under. Matched invoices get their "
            "voucher stamped automatically; anything not yet in the report is left "
            "untouched so you can try again once it's posted."
        )
        col_inv_up, col_rpt_up = st.columns(2)
        with col_inv_up:
            st.markdown("**📄 Coded Invoice PDFs**")
            folio_inv_files = st.file_uploader(
                "Upload invoices", type=["pdf"], accept_multiple_files=True,
                key="folio_inv_upload", label_visibility="collapsed",
            )
            if folio_inv_files:
                st.caption(f"{len(folio_inv_files)} invoice(s) loaded")
        with col_rpt_up:
            st.markdown("**📋 A/P Voucher Audit Listing (PDF)**")
            folio_report_file = st.file_uploader(
                "Upload audit report", type=["pdf"], accept_multiple_files=False,
                key="folio_report_upload", label_visibility="collapsed",
            )
            if folio_report_file:
                st.caption(f"Report: **{folio_report_file.name}**")

        col_run_f, col_clr_f, _ = st.columns([2, 2, 5])
        with col_run_f:
            run_folio = st.button(
                "🏷️ Assign Vouchers", type="primary", use_container_width=True,
                disabled=not (folio_inv_files and folio_report_file),
            )
        with col_clr_f:
            if st.button("🗑️ Clear results", use_container_width=True, key="folio_clear"):
                for k in ("folio_results", "folio_unmatched", "folio_skipped",
                          "folio_dl_selected", "folio_zip_sig", "folio_zip_bytes"):
                    st.session_state[k] = None
                st.rerun()

        if run_folio and folio_inv_files and folio_report_file:
            audit_records, session_no = parse_audit_report(folio_report_file.read())
            if not session_no:
                st.error(
                    "⚠️ Could not find the report's session number (the "
                    "\"(Session: ...)\" header) — can't build the voucher without "
                    "it. Please verify this is the correct A/P Voucher Audit Listing."
                )
            else:
                stamped, unmatched, skipped = [], [], []
                prog = st.progress(0, text="Matching invoices…")
                for fi, f in enumerate(folio_inv_files):
                    prog.progress((fi + 1) / len(folio_inv_files), text=f"Processing {f.name}…")
                    raw = f.read()
                    with pdfplumber.open(BytesIO(raw)) as _pdf:
                        peek_text = _pdf.pages[0].extract_text() or ""
                    if len(peek_text.strip()) < 200 and OCR_AVAILABLE:
                        ocr_text = _ocr_page1_best(raw)
                        if len(ocr_text.strip()) > len(peek_text.strip()):
                            peek_text = ocr_text
                    kind = _detect_invoice_kind(peek_text)

                    if kind == "bourret":
                        lines = [ln.strip() for ln in peek_text.splitlines() if ln.strip()]
                        invoice_no, _pod = _bourret_extract_ids(lines)
                    elif kind == "proden":
                        fields = _proden_parse_fields_from_text(peek_text)
                        invoice_no = fields["invoice_no"]
                    else:
                        invoice_no = extract_invoice_data(raw, f.name).get("invoice_no")

                    rec = audit_records.get(invoice_no) if invoice_no else None
                    if rec is None or not rec.get("voucher"):
                        unmatched.append({"filename": f.name, "invoice_no": invoice_no or "—"})
                        continue
                    if _already_has_folio(raw):
                        skipped.append({"filename": f.name, "invoice_no": invoice_no,
                                         "reason": "already has a voucher stamped"})
                        continue

                    folio = f"{session_no}-{rec['voucher']}"
                    try:
                        new_bytes = apply_folio_stamp(raw, folio, kind=kind)
                        stamped.append({
                            "filename": f.name, "pdf_bytes": new_bytes,
                            "invoice_no": invoice_no, "voucher": rec["voucher"], "folio": folio,
                        })
                    except Exception as e:
                        unmatched.append({"filename": f.name, "invoice_no": invoice_no,
                                           "error": str(e)})
                prog.progress(1.0, text="✅ Done")
                st.session_state["folio_results"]     = stamped
                st.session_state["folio_unmatched"]   = unmatched
                st.session_state["folio_skipped"]     = skipped
                st.session_state["folio_dl_selected"] = None
                st.session_state["folio_zip_sig"]     = None
                st.session_state["folio_zip_bytes"]   = None

        folio_results   = st.session_state.get("folio_results")
        folio_unmatched = st.session_state.get("folio_unmatched")
        folio_skipped   = st.session_state.get("folio_skipped")

        if folio_results is not None:
            st.divider()
            c1, c2, c3 = st.columns(3)
            with c1:
                st.markdown(
                    f"<div class='stat-box'><div class='stat-num green'>{len(folio_results)}</div>"
                    f"<div class='stat-lbl'>Vouchers assigned</div></div>",
                    unsafe_allow_html=True,
                )
            with c2:
                col_c = "amber" if folio_unmatched else "green"
                st.markdown(
                    f"<div class='stat-box'><div class='stat-num {col_c}'>{len(folio_unmatched or [])}</div>"
                    f"<div class='stat-lbl'>Not found in report</div></div>",
                    unsafe_allow_html=True,
                )
            with c3:
                col_c = "amber" if folio_skipped else "green"
                st.markdown(
                    f"<div class='stat-box'><div class='stat-num {col_c}'>{len(folio_skipped or [])}</div>"
                    f"<div class='stat-lbl'>Already had a voucher</div></div>",
                    unsafe_allow_html=True,
                )

            if folio_unmatched:
                with st.expander(f"⚠️ {len(folio_unmatched)} invoice(s) not found in the report"):
                    for item in folio_unmatched:
                        extra = f" — {item['error']}" if item.get("error") else ""
                        st.write(f"📄 {item['filename']}  (Invoice No: {item['invoice_no']}){extra}")

            if folio_skipped:
                with st.expander(f"⏭️ {len(folio_skipped)} invoice(s) skipped"):
                    for item in folio_skipped:
                        st.write(f"📄 {item['filename']} — {item['reason']}")

            if folio_results:
                st.markdown("<br>", unsafe_allow_html=True)
                _fzip_sig = tuple(item["filename"] for item in folio_results)
                if st.session_state.get("folio_zip_sig") == _fzip_sig:
                    zip_bytes = st.session_state["folio_zip_bytes"]
                    st.download_button(
                        f"⬇️ Download ZIP ({len(folio_results)}) — {len(zip_bytes) / 1_048_576:.1f} MB",
                        data=zip_bytes,
                        file_name=f"voucher_assigned_{date.today().strftime('%Y%m%d')}.zip",
                        mime="application/zip",
                        type="primary",
                        key="folio_zip_dl_ready",
                    )
                else:
                    if st.button("📦 Prepare ZIP", key="folio_zip_prepare", type="primary",
                                 help="Builds the ZIP only when you ask for it — avoids "
                                      "the browser stalling on large batches."):
                        st.session_state["folio_zip_bytes"] = make_zip(folio_results)
                        st.session_state["folio_zip_sig"]   = _fzip_sig
                        st.rerun()

                sel = st.session_state.get("folio_dl_selected")
                if sel is not None and sel < len(folio_results):
                    item = folio_results[sel]
                    st.success(f"✅ Ready: **{item['filename']}** — voucher `{item['folio']}`")
                    st.download_button(
                        f"⬇️ Download {item['filename']}",
                        data=item["pdf_bytes"],
                        file_name=item["filename"],
                        mime="application/pdf",
                        key="folio_dl_ready",
                        type="primary",
                    )

                st.divider()
                for i, item in enumerate(folio_results):
                    col1, col2 = st.columns([5, 1])
                    with col1:
                        st.markdown(
                            f"📄 **{item['filename']}**&nbsp;&nbsp;|&nbsp;&nbsp;"
                            f"Voucher: <code>{item['folio']}</code>",
                            unsafe_allow_html=True,
                        )
                    with col2:
                        if st.button("📥", key=f"folio_dl_{i}", use_container_width=True,
                                     help="Prepare this file's download"):
                            st.session_state.folio_dl_selected = i
                            st.rerun()


# ══════════════════════════════════════════════════════════════════════════════
# TAB — STATEMENT RECONCILIATION
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "recon":
    st.subheader("🧮 Statement Reconciliation")
    st.markdown(
        "Reconcile a vendor's **statement of account** against the accounting system "
        "and the invoice-copy tracking Excel. The tool walks every invoice on the "
        "statement and checks: is it registered in the system, does the amount match, "
        "do we have a copy on file, and does the PO on the statement match the PO on "
        "the file name."
    )

    vendor_keys = list(RECON_VENDORS.keys())
    recon_vendor = st.selectbox(
        "1️⃣ Vendor to reconcile",
        vendor_keys,
        format_func=lambda k: RECON_VENDORS[k]["label"],
    )
    st.caption(
        "The system extract and the invoice-copy tracking Excel are already scoped to "
        "this vendor when you export them — no extra filtering by name is applied; the "
        "vendor selection only decides which template is used to read the **statement**."
    )

    st.markdown("**2️⃣ Attach supporting files**")
    col_a, col_b, col_c = st.columns(3)
    with col_a:
        recon_statement_files = st.file_uploader(
            "📄 Statement of Account (PDF or Excel)",
            type=["pdf", "xlsx"],
            accept_multiple_files=True,
            key=f"recon_statement_{st.session_state.recon_upload_key}",
        )
        st.caption(
            "Upload more than one file if the vendor splits its statement "
            "(e.g. one per branch) — they'll be combined and reconciled "
            "together against a single system extract."
        )
    with col_b:
        recon_system_file = st.file_uploader(
            "🗄️ System extract (Excel)",
            type=["xlsx"],
            key=f"recon_system_{st.session_state.recon_upload_key}",
        )
    with col_c:
        recon_extraction_file = st.file_uploader(
            "📁 Invoice-copy tracking Excel (optional)",
            type=["xlsx"],
            key=f"recon_extraction_{st.session_state.recon_upload_key}",
        )

    st.markdown("**3️⃣ Statement period** — for the *In System, Not on Statement* check")
    col_p1, col_p2 = st.columns(2)
    with col_p1:
        recon_period_start = st.date_input(
            "From (invoice date)", value=None, format="YYYY-MM-DD",
            key=f"recon_period_start_{st.session_state.recon_upload_key}",
        )
    with col_p2:
        recon_period_end = st.date_input(
            "To — statement date", value=None, format="YYYY-MM-DD",
            key=f"recon_period_end_{st.session_state.recon_upload_key}",
        )
    st.caption(
        "Leave empty to use the statement's own dates: from its **oldest invoice** to its "
        "**as-of date** (the 'Date :' in the header, or the latest invoice date if the "
        "statement doesn't print one). System invoices dated in that range that are not "
        "on the statement and were still open on the statement date are listed; older "
        "periods, invoices after the statement date and invoices already paid by then "
        "are left out."
    )

    col_run, col_clear = st.columns([1, 5])
    with col_run:
        do_recon = st.button(
            "🧮 Reconcile", type="primary",
            disabled=not (recon_statement_files and recon_system_file),
        )
    with col_clear:
        if st.button("🗑️ Clear", key="recon_clear"):
            st.session_state.recon_results = None
            st.session_state.recon_zip = None
            st.session_state.recon_upload_key += 1
            st.rerun()

    if do_recon:
        try:
            vendor_cfg = RECON_VENDORS[recon_vendor]
            check_po = vendor_cfg.get("check_po", True)
            statement = []
            grand_total = 0.0
            grand_total_complete = True
            statement_dates = []
            for f in recon_statement_files:
                parsed = vendor_cfg["parse_statement"](f.name, f.read())
                file_records, file_grand_total = parsed[0], parsed[1]
                if len(parsed) > 2 and parsed[2] is not None:
                    statement_dates.append(parsed[2])
                statement.extend(file_records)
                if file_grand_total is None:
                    grand_total_complete = False
                else:
                    grand_total += file_grand_total
            grand_total = grand_total if grand_total_complete else None
            system = parse_system_extract(recon_system_file.read())
            extraction = (
                parse_extraction_excel(recon_extraction_file.read())
                if recon_extraction_file else {}
            )
            if not statement:
                st.error("Could not find any invoice lines in the statement(s). Check the file format.")
            else:
                buckets = reconcile_statement(statement, system, extraction, check_po)
                inv_dates = [r["invoice_date"] for r in statement if r.get("invoice_date")]
                period_start = recon_period_start or (min(inv_dates) if inv_dates else None)
                period_end = recon_period_end or (
                    max(statement_dates) if statement_dates
                    else (max(inv_dates) if inv_dates else None)
                )
                buckets["statement_period"] = (period_start, period_end)
                buckets["system_not_on_statement"] = find_system_not_on_statement(
                    statement, system, period_start, period_end
                )
                statement_total = sum((r.get("amount") or 0) for r in statement)
                st.session_state.recon_results = buckets
                st.session_state.recon_statement_total = statement_total
                st.session_state.recon_grand_total = grand_total
                st.session_state.recon_check_po = check_po
                st.session_state.recon_zip = make_recon_report(buckets, statement_total, grand_total, check_po)
        except Exception as e:
            st.error(f"Error during reconciliation: {e}")

    buckets = st.session_state.recon_results
    if buckets:
        statement_total = st.session_state.recon_statement_total
        grand_total = st.session_state.recon_grand_total
        check_po = st.session_state.recon_check_po
        if grand_total is not None:
            diff = round(statement_total - grand_total, 2)
            if abs(diff) <= 0.02:
                st.success(
                    f"✅ Statement total matches: file says **CAD {grand_total:,.2f}**, "
                    f"parsed lines add up to **CAD {statement_total:,.2f}**."
                )
            else:
                st.error(
                    f"⚠️ Statement total does **not** match: file says **CAD {grand_total:,.2f}**, "
                    f"parsed lines add up to **CAD {statement_total:,.2f}** (difference "
                    f"**CAD {diff:,.2f}**) — the file may not have been read correctly."
                )
        else:
            st.warning(
                f"Could not find a total figure on the statement to check against — "
                f"parsed lines add up to **CAD {statement_total:,.2f}**."
            )

        st.markdown("<br>", unsafe_allow_html=True)
        summary_df = pd.DataFrame(
            [
                (label,
                 "" if count is None else f"{count:,}",
                 "" if amount is None else f"{amount:,.2f}")
                for label, count, amount in build_recon_summary_rows(buckets, statement_total, check_po)
            ],
            columns=["Category", "Invoice Count", "Amount (CAD)"],
        )
        st.dataframe(summary_df, use_container_width=True, hide_index=True)

        sys_only = buckets.get("system_not_on_statement")
        if sys_only is not None:
            p_start, p_end = buckets.get("statement_period") or (None, None)
            fmt_d = lambda d: d.strftime("%Y-%m-%d") if d else "—"
            st.markdown(
                f"**🔎 In System, Not on Statement** — invoice date "
                f"{fmt_d(p_start)} → {fmt_d(p_end)}, still open on the statement date"
            )
            if sys_only:
                st.warning(
                    f"{len(sys_only)} invoice(s) registered in the system for "
                    f"**CAD {sum((r.get('amount') or 0) for r in sys_only):,.2f}** "
                    "are not on the vendor's statement — check for duplicates, "
                    "wrong invoice numbers or invoices the vendor hasn't posted."
                )
                st.dataframe(
                    pd.DataFrame([{
                        "Invoice": r["invoice_no"],
                        "Invoice date": fmt_d(r["invoice_date"]),
                        "System total": r["system_total"],
                        "Cost ctr": r["costctr"],
                        "Paid": "Yes" if r["paid"] else "No",
                        "Payment date": fmt_d(r["payment_date"]),
                        "Vendor ref": r["vendor_ref"] or "",
                    } for r in sys_only]),
                    use_container_width=True, hide_index=True,
                )
            else:
                st.success("Every open system invoice in the statement period is on the statement.")

        st.download_button(
            "⬇️ Download Reconciliation Report (Excel)",
            data=st.session_state.recon_zip,
            file_name=f"{recon_vendor}_reconciliation_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=False,
            type="primary",
        )
        st.caption(
            "Full invoice-level detail (including the **has copy** and **PO mismatch** "
            "columns on the Pending Registration sheet) is in the Excel report."
        )
    elif not (recon_statement_files or recon_system_file):
        st.info("📂 Upload the statement and the system extract to run the reconciliation.")


# ══════════════════════════════════════════════════════════════════════════════
# MONTH-END 112-000 REVIEW
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "monthend":
    from month_end_review import run_review, read_lists

    st.subheader("📒 Month-end 112-000 Review")
    st.markdown(
        "Upload the month's **classeur** (112-000, O-S CHQS, AP INVOICE, the 0101… system sheets and the "
        "statements 635108 / 218005 / NT0039 / holding). The tool fills the 112-000 summary with formulas and "
        "adds the sheets **Couru**, **Ajustes proveedor**, **Correcciones factura** and **Observaciones**."
    )
    if "me_upload_key" not in st.session_state:
        st.session_state.me_upload_key = 0
    col_up, col_clear = st.columns([5, 1])
    with col_up:
        me_file = st.file_uploader("1️⃣ Monthly classeur (.xlsx)", type=["xlsx"],
                                   key=f"me_uploader_{st.session_state.me_upload_key}")
    with col_clear:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🗑️ Clear", use_container_width=True, key="me_clear"):
            st.session_state.me_upload_key += 1
            for k in ("me_result", "me_lists", "me_src_name"):
                st.session_state.pop(k, None)
            st.rerun()

    if not me_file:
        st.info("📂 Upload the classeur to get started. Tip: start next month from last month's reviewed file, "
                "so the adjustment and correction lists carry over.")
    else:
        src_bytes = me_file.getvalue()
        if st.session_state.get("me_src_name") != me_file.name:
            st.session_state.me_src_name = me_file.name
            st.session_state.me_lists = read_lists(src_bytes)
            st.session_state.pop("me_result", None)
        adj0, fix0 = st.session_state.me_lists

        st.markdown("**2️⃣ Lists to apply** (loaded from the file if it already has them — add or edit rows here)")
        c1, c2 = st.columns(2)
        with c1:
            st.caption("Supplier adjustments — statement lines that are not invoices (excluded from the Couru)")
            adj_df = st.data_editor(
                pd.DataFrame(adj0 or [], columns=["Statement", "Number", "Description"]),
                num_rows="dynamic", use_container_width=True, key="me_adj",
                column_config={"Statement": st.column_config.SelectboxColumn(
                    options=["635108", "218005", "NT0039", "holding"], required=True)},
            )
        with c2:
            st.caption("Invoice-number corrections — booked in the system with a wrong number")
            fix_df = st.data_editor(
                pd.DataFrame(fix0 or [], columns=["Number in system", "Correct number", "Description"]),
                num_rows="dynamic", use_container_width=True, key="me_fix",
            )

        if st.button("📒 Run month-end review", type="primary", key="me_run"):
            clean = lambda df: [tuple("" if pd.isna(v) else str(v).strip() for v in row)
                                for row in df.itertuples(index=False)]
            with st.spinner("Comparing statements, system and payments…"):
                try:
                    st.session_state.me_result = run_review(src_bytes, clean(adj_df), clean(fix_df))
                except Exception as e:
                    st.session_state.pop("me_result", None)
                    st.error(f"Could not process the classeur: {e}")

        if st.session_state.get("me_result"):
            out_bytes, info = st.session_state.me_result
            st.divider()
            st.markdown("**3️⃣ Result**")
            cols = st.columns(len(info["couru"]))
            for col, c in zip(cols, info["couru"]):
                col.metric(f"Couru {c['statement']} · {c['invoices']} invoices", f"{c['gross']:,.2f} $")
            st.caption("Couru amounts include taxes and every listed invoice; the final D24:E27 values follow the "
                       "'Incluir' and 'Factor tax' columns of the Couru sheet.")

            st.markdown("**Statement breakdown**")
            st.dataframe(pd.DataFrame(info["cuadre"]).fillna(0), use_container_width=True, hide_index=True)

            st.markdown("**Outstanding payments (O-S CHQS) found in AP INVOICE**")
            st.dataframe(pd.DataFrame([{
                "Vendor": p["vend"], "O-S CHQS": p["amt"], "Payment no.": p["pay"] or "NOT FOUND",
                "Invoices": p["n"], "Invoice total": round(p["invsum"], 2),
                "Difference": round(p["amt"] - p["invsum"], 2)} for p in info["payments"]]),
                use_container_width=True, hide_index=True)

            st.markdown("**Points to review**")
            for p in info["points"]:
                st.markdown(f"- {p}")

            base = me_file.name.rsplit(".", 1)[0]
            st.download_button(
                "⬇️ Download reviewed classeur",
                data=out_bytes,
                file_name=f"{base}_revisado.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary", use_container_width=True, key="me_dl",
            )


# ══════════════════════════════════════════════════════════════════════════════
# TAB 6 — PAYMENT PACKAGER
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "payment":
    st.subheader("💳 Payment Packager — Build the invoice packages for a payment run")
    st.markdown(
        "This tool works entirely through **upload / download** — it does **not** need access "
        "to your computer's folders or network drives, so it works from any browser without "
        "installing anything. Invoices are matched by **invoice number**: the first **8 "
        "characters** of each PDF's filename, against the **Reference** column (column **E**) "
        "of the AP payment report.\n\n"
        "1. Upload the **payment report** (Excel/CSV) — the list of invoices to pay.\n"
        "2. Add each **unpaid folder** separately (its name/vendor + all its current PDFs, "
        "paid or not) — one folder at a time, as many as you need.\n"
        "3. Click **Build payment packages** — you'll get a ZIP for the **Paid folder (AP / "
        "Vendors)**, a ZIP for the **payment-number folder (Finance)**, and — for each unpaid "
        "folder you added — a ready-to-swap-in **updated unpaid ZIP** with the paid invoices "
        "already removed, so you replace the whole folder instead of hunting files to delete."
    )

    def _pay_clean_ref(v) -> str:
        if v is None:
            return ""
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        s = str(v).strip()
        if not s or s.lower() == "nan":
            return ""
        if re.fullmatch(r"\d+\.0+", s):
            s = s.split(".")[0]
        return s

    # ── 1. Payment report ────────────────────────────────────────────────────
    st.markdown("**1. Payment report (invoices to pay)**")
    pay_list_file = st.file_uploader(
        "Excel or CSV with the invoices selected for payment",
        type=["xlsx", "xls", "csv"],
        key="pay_list_upload",
    )

    pay_invoices = []
    if pay_list_file:
        df_pay = None
        try:
            if pay_list_file.name.lower().endswith(".csv"):
                df_pay = pd.read_csv(pay_list_file)
            else:
                df_pay = pd.read_excel(pay_list_file)
        except Exception as e:
            st.error(f"Could not read the file: {e}")

        if df_pay is not None and len(df_pay.columns):
            guess_idx = 4 if len(df_pay.columns) > 4 else 0
            for i, c in enumerate(df_pay.columns):
                if re.search(r"reference|referencia", str(c), re.I):
                    guess_idx = i
                    break
            pay_col = st.selectbox(
                "Column with the invoice number (defaults to column E — Reference)",
                options=list(df_pay.columns),
                index=guess_idx,
                key="pay_col_select",
            )
            st.caption(
                "Compared against the first 8 characters of each PDF's filename — "
                "e.g. `92006209_ML_24289954.pdf` → `92006209`."
            )
            pay_invoices = [
                _pay_clean_ref(v) for v in df_pay[pay_col].tolist()
            ]
            pay_invoices = [v for v in pay_invoices if v]
            st.caption(f"{len(pay_invoices)} invoice(s) loaded from **{pay_col}**")

    st.divider()

    # ── 2. Unpaid folders, added one at a time ──────────────────────────────
    st.markdown("**2. Unpaid folders**")
    st.caption(
        "Add every unpaid folder that might contain a selected invoice. Upload **all** the PDFs "
        "currently in that folder (not just the ones being paid) so the tool can hand back a "
        "complete, ready-to-swap-in replacement for it. If you upload everything in one single "
        "batch instead of folder by folder, any label works (e.g. `Unpaid`) — it's only used to "
        "name the ZIP you get back, it doesn't affect the matching."
    )

    existing_labels = {b["label"].lower() for b in st.session_state.payment_batches}
    _pay_form_key = st.session_state.payment_batch_form_key

    if st.session_state.payment_batches:
        _pay_total_mb = sum(
            len(f["bytes"]) for b in st.session_state.payment_batches for f in b["files"]
        ) / (1024 * 1024)
        cap_col, clr_col = st.columns([5, 1])
        with cap_col:
            st.caption(f"📦 {_pay_total_mb:,.1f} MB currently held in this session across all folders.")
        with clr_col:
            if st.button("🗑️ Clear all", key="pay_clear_all", use_container_width=True):
                st.session_state.payment_batches = []
                st.session_state.payment_result = None
                st.rerun()

    fc1, fc2 = st.columns([1, 2])
    with fc1:
        batch_label = st.text_input(
            "Folder name / vendor No.",
            placeholder="0101000430",
            key=f"pay_batch_label_{_pay_form_key}",
        )
    with fc2:
        batch_files = st.file_uploader(
            "All PDFs currently in that folder", type=["pdf"], accept_multiple_files=True,
            key=f"pay_batch_files_{_pay_form_key}",
        )
    add_batch = st.button("➕ Add this folder")

    if add_batch:
        label = batch_label.strip()
        if not label:
            st.warning("Enter a folder name / vendor number first.")
        elif label.lower() in existing_labels:
            st.warning(f"'{label}' was already added — remove it below first if you want to replace it.")
        elif not batch_files:
            st.warning("Upload that folder's PDFs first.")
        else:
            st.session_state.payment_batches.append({
                "label": label,
                "files": [{"name": f.name, "bytes": f.getvalue()} for f in batch_files],
            })
            st.session_state.payment_batch_form_key += 1
            st.rerun()

    if st.session_state.payment_batches:
        for i, b in enumerate(st.session_state.payment_batches):
            bc1, bc2 = st.columns([6, 1])
            with bc1:
                st.write(f"📁 **{b['label']}** — {len(b['files'])} file(s)")
            with bc2:
                if st.button("🗑️", key=f"pay_batch_del_{i}"):
                    st.session_state.payment_batches.pop(i)
                    st.rerun()
    else:
        st.info("No unpaid folders added yet.")

    st.divider()

    # ── 3. Payment number ─────────────────────────────────────────────────────
    st.markdown("**3. Payment number**")
    payment_no_txt = st.text_input(
        "Used to name the Finance package/folder",
        value="",
        placeholder="e.g. PAY-2026-08-17-001",
        key="pay_number_input",
    )

    st.divider()

    can_build = bool(pay_invoices and st.session_state.payment_batches and payment_no_txt.strip())
    if st.button("📦 Build payment packages", type="primary", disabled=not can_build):
        # Index every uploaded file across all folders, by invoice No. (first 8 chars of filename).
        upload_index = {}
        for b in st.session_state.payment_batches:
            for f in b["files"]:
                inv_key = f["name"][:8]
                upload_index.setdefault(inv_key, []).append(f)

        rows = []
        for inv_no in pay_invoices:
            matches = upload_index.get(inv_no, [])
            if len(matches) == 1:
                status = "found"
            elif len(matches) > 1:
                status = "duplicate"
            else:
                status = "not_found"
            rows.append({"invoice_no": inv_no, "matches": matches, "status": status})

        to_pack = [r for r in rows if r["status"] == "found"]
        paid_keys = {r["invoice_no"] for r in to_pack}

        # Paid and Finance folders get the exact same set of files — build the
        # ZIP once and reuse its bytes for both instead of duplicating it in memory.
        zip_paid_buf = BytesIO()
        with zipfile.ZipFile(zip_paid_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for r in to_pack:
                zf.writestr(r["matches"][0]["name"], r["matches"][0]["bytes"])
        zip_paid_bytes = zip_paid_buf.getvalue()

        payment_no_clean = payment_no_txt.strip()

        # Everything that will also go into the combined "download all" ZIP.
        all_entries = []
        for r in to_pack:
            all_entries.append((f"Facturas Pagadas (AP)/{r['matches'][0]['name']}", r["matches"][0]["bytes"]))
            all_entries.append((f"Finanzas - {payment_no_clean}/{r['matches'][0]['name']}", r["matches"][0]["bytes"]))

        # One "updated unpaid" ZIP per folder — everything except what just got paid.
        remaining_zips = []
        for b in st.session_state.payment_batches:
            remaining = [f for f in b["files"] if f["name"][:8] not in paid_keys]
            buf = BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for f in remaining:
                    zf.writestr(f["name"], f["bytes"])
            buf.seek(0)
            remaining_zips.append({
                "label": b["label"],
                "zip": buf.getvalue(),
                "removed": len(b["files"]) - len(remaining),
                "remaining": len(remaining),
            })
            safe_label = b["label"].replace("/", "-").replace("\\", "-")
            for f in remaining:
                all_entries.append((f"Unpaid - {safe_label}/{f['name']}", f["bytes"]))

        report_rows = [{
            "Invoice No":    r["invoice_no"],
            "File":          r["matches"][0]["name"] if len(r["matches"]) == 1 else
                              "; ".join(m["name"] for m in r["matches"]) if r["matches"] else "",
            "Status": {"found": "Packaged", "duplicate": "Duplicate — review",
                       "not_found": "Not found"}[r["status"]],
        } for r in rows]
        buf_report = BytesIO()
        with pd.ExcelWriter(buf_report, engine="openpyxl") as xl_writer:
            pd.DataFrame(report_rows).to_excel(xl_writer, index=False)
        buf_report.seek(0)
        all_entries.append((f"Checklist_{payment_no_clean}.xlsx", buf_report.getvalue()))

        zip_all_buf = BytesIO()
        with zipfile.ZipFile(zip_all_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for arcname, data in all_entries:
                zf.writestr(arcname, data)
        zip_all_buf.seek(0)

        st.session_state.payment_result = {
            "payment_no":     payment_no_clean,
            "rows":           [{
                "invoice_no": r["invoice_no"],
                "status":     r["status"],
                "files":      [m["name"] for m in r["matches"]],
            } for r in rows],
            "zip_paid":       zip_paid_bytes,
            "zip_finance":    zip_paid_bytes,
            "report_xlsx":    buf_report.getvalue(),
            "remaining_zips": remaining_zips,
            "zip_all":        zip_all_buf.getvalue(),
        }

    # ── Results ───────────────────────────────────────────────────────────────
    result = st.session_state.get("payment_result")
    if result:
        rows        = result["rows"]
        n_found     = sum(1 for r in rows if r["status"] == "found")
        n_dup       = sum(1 for r in rows if r["status"] == "duplicate")
        n_not_found = sum(1 for r in rows if r["status"] == "not_found")

        c1, c2, c3, c4 = st.columns(4)
        with c1:
            st.markdown(
                f"<div class='stat-box'><div class='stat-num blue'>{len(rows)}</div>"
                f"<div class='stat-lbl'>Selected</div></div>", unsafe_allow_html=True)
        with c2:
            st.markdown(
                f"<div class='stat-box'><div class='stat-num green'>{n_found}</div>"
                f"<div class='stat-lbl'>Packaged</div></div>", unsafe_allow_html=True)
        with c3:
            col_c = "amber" if n_dup else "green"
            st.markdown(
                f"<div class='stat-box'><div class='stat-num {col_c}'>{n_dup}</div>"
                f"<div class='stat-lbl'>Duplicate — review</div></div>", unsafe_allow_html=True)
        with c4:
            col_c = "red" if n_not_found else "green"
            st.markdown(
                f"<div class='stat-box'><div class='stat-num {col_c}'>{n_not_found}</div>"
                f"<div class='stat-lbl'>Not found</div></div>", unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        if n_dup:
            st.warning(
                "⚠️ Some invoice numbers matched more than one uploaded PDF (same first 8 "
                "characters, possibly in different folders) — those are skipped automatically "
                "(in both the paid package and every 'updated unpaid' ZIP) so the wrong file "
                "isn't moved. Resolve them manually, then rebuild."
            )
        if n_not_found:
            st.info(
                "ℹ️ Invoice numbers marked **Not found** weren't among the uploaded PDFs — check "
                "the number or upload the right folder and build the packages again."
            )

        if n_found:
            st.success(f"✅ {n_found} invoice(s) packaged.")

            st.download_button(
                "⬇️ Download everything (ZIP)",
                data=result["zip_all"],
                file_name=f"pago_{result['payment_no']}_completo.zip",
                mime="application/zip",
                type="primary",
                use_container_width=True,
            )
            st.caption(
                "Contains the Paid folder, the Finance folder, the checklist, and every "
                "updated unpaid folder — each in its own subfolder, ready to copy into place."
            )
            st.markdown("<br>", unsafe_allow_html=True)

            with st.expander("Or download each piece separately"):
                dcol1, dcol2, dcol3 = st.columns(3)
                with dcol1:
                    st.download_button(
                        "⬇️ Paid folder ZIP (AP / Vendors)",
                        data=result["zip_paid"],
                        file_name=f"facturas_pagadas_{date.today().strftime('%Y%m%d')}.zip",
                        mime="application/zip",
                        use_container_width=True,
                    )
                with dcol2:
                    st.download_button(
                        "⬇️ Finance ZIP (payment " + result["payment_no"] + ")",
                        data=result["zip_finance"],
                        file_name=f"pago_{result['payment_no']}.zip",
                        mime="application/zip",
                        use_container_width=True,
                    )
                with dcol3:
                    st.download_button(
                        "⬇️ Checklist (Excel)",
                        data=result["report_xlsx"],
                        file_name=f"payment_checklist_{result['payment_no']}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

                st.markdown("**📁 Updated unpaid folders — replace each folder's contents with its ZIP**")
                for rz in result["remaining_zips"]:
                    safe_label = re.sub(r"[^A-Za-z0-9_.-]+", "_", rz["label"])
                    st.download_button(
                        f"⬇️ Unpaid — {rz['label']}  ({rz['removed']} removed, {rz['remaining']} remaining)",
                        data=rz["zip"],
                        file_name=f"unpaid_{safe_label}_{date.today().strftime('%Y%m%d')}.zip",
                        mime="application/zip",
                        key=f"pay_remaining_dl_{safe_label}",
                        use_container_width=True,
                    )

            st.info(
                "💡 **Next steps:** unzip the Paid ZIP into your **AP / Vendors paid** folder, "
                "unzip the Finance ZIP into the **payment-number** folder, then for each unpaid "
                "folder listed above, **delete everything inside it and unzip its updated ZIP in "
                "its place** — no need to search for and delete individual files."
            )


# ══════════════════════════════════════════════════════════════════════════════
# TAB 7 — DATABASE
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "database":
    db_t1, db_t2 = st.tabs(["🏢 Vendors / Cost Centres", "📊 GL Accounts"])

    with db_t1:
        st.subheader("Vendor Table")
        st.caption("Maps the **prefix** (first 2 letters of the Order No.) → Vendor and Cost Centre")
        df_prov = pd.DataFrame(st.session_state.proveedores)
        edited_prov = st.data_editor(
            df_prov,
            column_config={
                "prefijo": st.column_config.TextColumn("Prefix", width="small",
                    help="First 2 letters of the customer Order No."),
                "vendor":  st.column_config.TextColumn("Vendor No.", width="medium"),
                "cc":      st.column_config.TextColumn("Cost Centre", width="medium"),
            },
            num_rows="dynamic",
            use_container_width=True,
            key="prov_editor",
        )
        if st.button("💾 Save changes — Vendors", type="primary"):
            new_prov = []
            for r in edited_prov.to_dict("records"):
                pref = r.get("prefijo")
                if pref and str(pref).strip() and str(pref).strip().upper() != "NAN":
                    new_prov.append({
                        "prefijo": str(pref).strip().upper(),
                        "vendor":  str(r.get("vendor", "")).strip(),
                        "cc":      str(r.get("cc", "")).strip(),
                    })
            st.session_state.proveedores = new_prov
            ok, msg = persist_db()
            report_persist(ok, msg)
            st.success(f"✅ Vendor table updated — {len(new_prov)} vendors saved")
            if ok:
                st.rerun()

    with db_t2:
        st.subheader("GL Codes Table")
        st.caption("Maps the **product code** from the invoice → GL Account")
        df_gl = pd.DataFrame(st.session_state.gl_codes)
        edited_gl = st.data_editor(
            df_gl,
            column_config={
                "codigo": st.column_config.TextColumn("Product Code", width="medium"),
                "gl":     st.column_config.TextColumn("GL Account", width="medium"),
            },
            num_rows="dynamic",
            use_container_width=True,
            key="gl_editor",
        )
        if st.button("💾 Save changes — GL", type="primary"):
            new_gl = []
            for r in edited_gl.to_dict("records"):
                cod = r.get("codigo")
                gl  = r.get("gl")
                if cod and str(cod).strip() and str(cod).strip().upper() != "NAN":
                    new_gl.append({
                        "codigo": str(cod).strip().upper(),
                        "gl":     str(gl).strip() if gl and str(gl).strip().upper() != "NAN" else "",
                    })
            st.session_state.gl_codes = new_gl
            ok, msg = persist_db()
            report_persist(ok, msg)
            st.success(f"✅ GL table updated — {len(new_gl)} codes saved")
            if ok:
                st.rerun()

        st.divider()
        st.subheader("📥 Import from Excel (maestro_contable.xlsx)")
        xl_up = st.file_uploader("Upload Excel file", type=["xlsx"], key="xl_import")
        if xl_up:
            try:
                wb = openpyxl.load_workbook(xl_up)
                imported_vendors = 0
                imported_gl = 0

                if "proveedores" in wb.sheetnames:
                    ws = wb["proveedores"]
                    new_proveedores = []
                    for r in ws.iter_rows(min_row=2, values_only=True):
                        if len(r) >= 3 and r[0] not in (None, ""):
                            new_proveedores.append({
                                "prefijo": str(r[0]).strip(),
                                "vendor":  str(r[1]).strip() if r[1] is not None else "",
                                "cc":      str(r[2]).strip() if r[2] is not None else "",
                            })
                    if new_proveedores:
                        st.session_state.proveedores = new_proveedores
                        imported_vendors = len(new_proveedores)

                if "cuentas_gl" in wb.sheetnames:
                    ws = wb["cuentas_gl"]
                    new_gl = []
                    for r in ws.iter_rows(min_row=2, values_only=True):
                        if len(r) >= 2 and r[0] not in (None, "") and r[1] not in (None, ""):
                            new_gl.append({
                                "codigo": str(r[0]).strip(),
                                "gl":     str(r[1]).strip(),
                            })
                    if new_gl:
                        st.session_state.gl_codes = new_gl
                        imported_gl = len(new_gl)

                if imported_vendors == 0 and imported_gl == 0:
                    st.warning(
                        "⚠️ No data imported. Make sure the Excel has sheets named "
                        "**'proveedores'** and/or **'cuentas_gl'** with data starting on row 2."
                    )
                else:
                    ok, msg = persist_db()
                    report_persist(ok, msg)
                    st.success(
                        f"✅ Imported: {imported_vendors} vendors, {imported_gl} GL codes"
                    )
                    if ok:
                        st.rerun()
            except Exception as e:
                st.error(f"Error importing Excel: {e}")


# ══════════════════════════════════════════════════════════════════════════════
# TAB 8 — SETTINGS
# ══════════════════════════════════════════════════════════════════════════════
if active_module == "settings":
    st.subheader("General Settings")
    col1, col2 = st.columns(2)

    with col1:
        st.markdown("**👥 System Users**")
        users_txt = st.text_area(
            "One user per line:",
            value="\n".join(st.session_state.usuarios),
            height=130,
        )
        if st.button("💾 Save users"):
            new_users = [u.strip() for u in users_txt.splitlines() if u.strip()]
            if new_users:
                st.session_state.usuarios = new_users
                report_persist(*persist_db())
                st.success(f"✅ {len(new_users)} user(s) saved")
            else:
                st.warning("The list cannot be empty")

    with col2:
        st.markdown("**📍 Stamp Position on PDF**")
        st.caption("Invoice PDFs are landscape (792 × 612 pts). The stamp has a white background with a red border.")

        c_x, c_y = st.columns(2)
        with c_x:
            new_sx = st.number_input("X — from left", 0, 780, st.session_state.stamp_x, step=5)
        with c_y:
            new_sy = st.number_input("Y — stamp top (from bottom)", 0, 610, st.session_state.stamp_y_top, step=5)

        c_w, c_h = st.columns(2)
        with c_w:
            new_sw = st.number_input("Width", 80, 400, st.session_state.stamp_w, step=5)
        with c_h:
            new_sh = st.number_input("Height", 40, 200, st.session_state.stamp_h, step=5)

        if st.button("💾 Save position"):
            st.session_state.stamp_x     = new_sx
            st.session_state.stamp_y_top = new_sy
            st.session_state.stamp_w     = new_sw
            st.session_state.stamp_h     = new_sh
            st.success("✅ Position updated")

        st.info(
            "💡 **Default values (centred top):** X=281, Y=594, Width=230, Height=82  \n"
            "Adjust if the stamp does not land in the correct area of the invoice."
        )

    st.divider()

    with st.expander("ℹ️ System Information"):
        st.markdown(f"""
        **Atlantic Invoice Tools v3.0**

        **Workflow:**
        1. **✂️ Split** — Upload Atlantic batch PDFs → auto-detect invoices → split into individual files
           named `{{Invoice No}} {{CC}} {{BOL}}.pdf`
        2. **🔗 Match** — Upload split invoices + PO PDFs → merge matched pairs
        3. **📤 Codify** — Stamp invoices with Vendor / CC / GL / Date

        **Split naming logic:**
        - Invoice No: from `INVOICE No/No DE FACTURE` field
        - CC: first 2 chars of Customer Order No. → lookup in Vendor table → first 2 chars of `cc` field
          *(e.g. MD → EV01 → **EV**)*
        - BOL: second line of Bill of Lading column if two lines exist, otherwise the single line value

        **Coding logic:**
        - The first **2 characters** of the Customer Order No. determine the CC prefix
        - The prefix is looked up in the **Vendor table** → Vendor + Cost Centre
        - The **Product Code** is extracted from the invoice and looked up in the **GL table** → GL Account
        - **Type-6 invoice exception:** if the invoice No. starts with `6` →
          Vendor = `{VENDOR_EXCEPCION}` (fixed), CC = manual user selection

        **Vendors in database:** {len(st.session_state.proveedores)}
        **GL codes in database:** {len(st.session_state.gl_codes)}
        **Users:** {', '.join(st.session_state.usuarios)}
        """)


