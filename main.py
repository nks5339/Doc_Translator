"""
main.py — Mirror-Image Document Translator
Core logic: parse, translate (Bhashini + LLM context), reconstruct.
Optimised for speed with fast-fail connectivity checks, aggressive timeouts,
and verbose terminal logging at every step.
"""

import os
import io
import re
import json
import copy
import uuid
import time
import shutil
import logging
import tempfile
import textwrap
import base64
from typing import List, Dict, Any, Optional, Tuple
from pathlib import Path

import requests
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Pt, Emu
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import load_workbook
from openpyxl.styles import Font as XlFont, Alignment as XlAlignment
from PIL import Image
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from openai import OpenAI

# ---------------------------------------------------------------------------
# Logging — verbose, coloured-like format
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s │ %(levelname)-7s │ %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("doc_translator")
# Silence noisy third-party debug logs
logging.getLogger("httpx").setLevel(logging.WARNING)
logging.getLogger("httpcore").setLevel(logging.WARNING)
logging.getLogger("openai").setLevel(logging.WARNING)
logging.getLogger("urllib3").setLevel(logging.WARNING)
logging.getLogger("multipart").setLevel(logging.WARNING)

# ---------------------------------------------------------------------------
# Custom Exceptions
# ---------------------------------------------------------------------------
class TranslationError(Exception): pass
class ParseError(Exception): pass
class ReconstructionError(Exception): pass
class OCRError(Exception): pass

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

BHASHINI_BASE_URL = os.getenv("BHASHINI_BASE_URL", "https://dhruva-api.bhashini.gov.in/services/inference/pipeline")
BHASHINI_USER_ID  = os.getenv("BHASHINI_USER_ID", "227fb12cebf2421ea8dabf7afbe79900")
BHASHINI_API_KEY  = os.getenv("BHASHINI_API_KEY", "4948c89cd8-5922-4f76-8e7d-7b248ecf72f1")
BHASHINI_INFERENCE_API_KEY = os.getenv("BHASHINI_INFERENCE_API_KEY", "iCBkifekiOs_veI61EZT9go8i08GsxMNxueAPOnPIXZhC_puLYbMsVa2j1OdA1zp")

LLM_BASE_URL = os.getenv("LLM_BASE_URL", "http://localhost:11434/v1")
LLM_MODEL    = os.getenv("LLM_MODEL", "gpt-oss:latest")
OCR_MODEL    = os.getenv("OCR_MODEL", "glm-ocr:latest")
ENABLE_OCR   = os.getenv("ENABLE_OCR", "true").lower() == "true"

MAX_FILE_SIZE_MB   = int(os.getenv("MAX_FILE_SIZE_MB", "50"))
BHASHINI_BATCH_SIZE = int(os.getenv("BHASHINI_BATCH_SIZE", "25"))
LLM_BATCH_SIZE     = int(os.getenv("LLM_BATCH_SIZE", "20"))
MAX_RETRIES        = int(os.getenv("MAX_RETRIES", "2"))
BHASHINI_TIMEOUT   = int(os.getenv("BHASHINI_TIMEOUT", "15"))   # seconds per request
LLM_TIMEOUT        = int(os.getenv("LLM_TIMEOUT", "30"))        # seconds per LLM call
OCR_TIMEOUT        = int(os.getenv("OCR_TIMEOUT", "10"))         # seconds per OCR call

UPLOAD_DIR = Path(tempfile.gettempdir()) / "doc_translator_sessions"
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Connectivity checks — run once at startup, cache results
# ---------------------------------------------------------------------------
_llm_available: Optional[bool] = None
_bhashini_available: Optional[bool] = None

def _check_llm_available() -> bool:
    """Quick 3-second probe to see if LLM endpoint is reachable."""
    global _llm_available
    if _llm_available is not None:
        return _llm_available
    try:
        r = requests.get(f"{LLM_BASE_URL}/models", timeout=3)
        _llm_available = r.status_code == 200
    except Exception:
        _llm_available = False
    if _llm_available:
        logger.info("✓ LLM endpoint reachable at %s", LLM_BASE_URL)
    else:
        logger.warning("✗ LLM endpoint NOT reachable at %s — skipping refinement & OCR", LLM_BASE_URL)
    return _llm_available

def _check_bhashini_available(force: bool = False) -> bool:
    """Quick probe to see if Bhashini API is reachable."""
    global _bhashini_available
    if _bhashini_available is not None and not force:
        return _bhashini_available
    try:
        r = requests.options(BHASHINI_BASE_URL, timeout=5)
        _bhashini_available = r.status_code < 500
    except Exception:
        _bhashini_available = False
    if _bhashini_available:
        logger.info("✓ Bhashini API reachable")
    else:
        logger.warning("✗ Bhashini API NOT reachable — translations will use fallback")
    return _bhashini_available

# Run checks at import time so the user sees status immediately
logger.info("=" * 60)
logger.info("Mirror-Image Document Translator — starting up")
logger.info("=" * 60)
_check_bhashini_available()
_check_llm_available()
logger.info("OCR enabled: %s", ENABLE_OCR and _llm_available)
logger.info("=" * 60)

# ---------------------------------------------------------------------------
# Hindi font
# ---------------------------------------------------------------------------
HINDI_FONT_NAME = "NotoSansDevanagari"
_hindi_font_registered = False
_hindi_font_path: Optional[str] = None

def _ensure_hindi_font():
    global _hindi_font_registered, _hindi_font_path
    if _hindi_font_registered:
        return True
    candidates = [
        Path(__file__).parent / "fonts" / "NotoSansDevanagari-Regular.ttf",
        Path("C:/Windows/Fonts/Nirmala.ttc"),
        Path("C:/Windows/Fonts/NirmalaB.ttf"),
        Path("C:/Windows/Fonts/Nirmala.ttf"),
        Path("C:/Windows/Fonts/ARIALUNI.TTF"),
        Path("/usr/share/fonts/truetype/noto/NotoSansDevanagari-Regular.ttf"),
    ]
    for p in candidates:
        if p.exists():
            try:
                if str(p).lower().endswith(".ttc"):
                    pdfmetrics.registerFont(TTFont(HINDI_FONT_NAME, str(p), subfontIndex=0))
                else:
                    pdfmetrics.registerFont(TTFont(HINDI_FONT_NAME, str(p)))
                _hindi_font_registered = True
                _hindi_font_path = str(p)
                logger.info("✓ Hindi font registered: %s", p.name)
                return True
            except Exception as exc:
                logger.warning("Font registration failed for %s: %s", p, exc)
    logger.warning("No Devanagari font found — PDF Hindi text may render incorrectly")
    return False

# ---------------------------------------------------------------------------
# Session helpers
# ---------------------------------------------------------------------------
def create_session() -> str:
    sid = uuid.uuid4().hex[:12]
    (UPLOAD_DIR / sid).mkdir(parents=True, exist_ok=True)
    logger.debug("Session created: %s", sid)
    return sid

def session_dir(session_id: str) -> Path:
    return UPLOAD_DIR / session_id

def cleanup_session(session_id: str):
    d = session_dir(session_id)
    if d.exists():
        shutil.rmtree(d, ignore_errors=True)
        logger.debug("Session cleaned: %s", session_id)

# ---------------------------------------------------------------------------
# Translation filter — skip dates, numbers, codes, etc.
# ---------------------------------------------------------------------------
_PURE_NUMERIC_RE = re.compile(r'^[\d\s,.\-/\\:%$€£¥₹#()+°\'"×xX*&^~`|;]+$')
# Reference codes / IDs: "INV-2024-0042", "PO-123", "ABC/456", "REF:789"
_CODE_RE = re.compile(
    r'^[A-Z]{2,}[\-/:.#][A-Z0-9\-/:.#]+$'        # INV-2024-0042, PO/123
    r'|^[A-Z0-9]{2,}[\-/][A-Z0-9\-/]+$'           # ABC-123-XYZ
    r'|^[A-Z]+\d+$'                                 # INV0042, PO123
    r'|^\d+[A-Z]+\d*$',                             # 123ABC, 42XYZ5
    re.IGNORECASE,
)
_DATE_RE = re.compile(
    r'^\d{1,4}[\-/\.]\d{1,2}([\-/\.]\d{1,4})?$'                        # dd/mm/yyyy
    r'|^\d{1,2}\s*(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*[\s,]*\d{0,4}$'   # 15 March 2024
    r'|^(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*[\s,.-]*\d{1,4}[\s,.-]*\d{0,4}$'  # March 15, 2024
    r'|^\d{1,2}(?:st|nd|rd|th)?\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*[\s,]*\d{0,4}$',  # 1st March 2024
    re.IGNORECASE,
)
_TIME_RE = re.compile(r'^\d{1,2}:\d{2}(:\d{2})?(\s*[AaPp][Mm])?$')
_EMAIL_RE = re.compile(r'^[\w.+-]+@[\w\-]+\.[\w.]+$')
_URL_RE = re.compile(r'^https?://\S+$', re.IGNORECASE)


def _should_translate(text: str) -> bool:
    """Return True only if text contains meaningful English prose to translate."""
    stripped = text.strip()
    if not stripped:
        return False
    # Already contains Devanagari script
    if re.search(r'[\u0900-\u097F]', stripped):
        return False
    # Pure numbers, symbols, punctuation
    if _PURE_NUMERIC_RE.match(stripped):
        return False
    # Reference codes / IDs (INV-2024-0042, PO/123, etc.)
    if _CODE_RE.match(stripped):
        return False
    # Date patterns
    if _DATE_RE.match(stripped):
        return False
    # Ordinal numbers: 1st, 2nd, 3rd, 16th — keep as-is
    if re.match(r'^\d+(?:st|nd|rd|th)$', stripped, re.IGNORECASE):
        return False
    # Standalone ordinal suffixes (from superscript spans in PDFs): "th", "st", etc.
    if re.match(r'^(?:st|nd|rd|th)$', stripped, re.IGNORECASE):
        return False
    # Standalone month names — keep in English for government documents
    if re.match(r'^(?:January|February|March|April|May|June|July|August|September|October|November|December)$', stripped, re.IGNORECASE):
        return False
    # Time
    if _TIME_RE.match(stripped):
        return False
    # Email / URL
    if _EMAIL_RE.match(stripped) or _URL_RE.match(stripped):
        return False
    # Too few alphabetic characters — not real prose
    alpha_count = sum(1 for c in stripped if c.isalpha())
    if alpha_count < 2:
        return False
    return True


# ---------------------------------------------------------------------------
# Abbreviation expansion — give Bhashini full words for correct translation
# ---------------------------------------------------------------------------
# Compound abbreviations first (more specific), then single-word ones.
# Order matters: "Sr. No." must match before "Sr." alone.
_ABBREV_RULES = [
    # ---- Compound: X + No. ----
    (re.compile(r'\bS\.?\s*No\.', re.IGNORECASE),    'Serial Number'),
    (re.compile(r'\bSl\.?\s*No\.', re.IGNORECASE),   'Serial Number'),
    (re.compile(r'\bSr\.?\s*No\.', re.IGNORECASE),   'Serial Number'),
    (re.compile(r'\bRef\.?\s*No\.', re.IGNORECASE),   'Reference Number'),
    (re.compile(r'\bAcc\.?\s*No\.', re.IGNORECASE),   'Account Number'),
    (re.compile(r'\bA/C\s*No\.', re.IGNORECASE),      'Account Number'),
    (re.compile(r'\bPh\.?\s*No\.', re.IGNORECASE),    'Phone Number'),
    (re.compile(r'\bReg\.?\s*No\.', re.IGNORECASE),   'Registration Number'),
    (re.compile(r'\bEmp\.?\s*No\.', re.IGNORECASE),   'Employee Number'),
    (re.compile(r'\bInv\.?\s*No\.', re.IGNORECASE),   'Invoice Number'),
    (re.compile(r'\bP\.?O\.?\s*No\.', re.IGNORECASE), 'Purchase Order Number'),
    (re.compile(r'\bRoll\s*No\.', re.IGNORECASE),     'Roll Number'),
    (re.compile(r'\bBill\s*No\.', re.IGNORECASE),     'Bill Number'),
    (re.compile(r'\bVoucher\s*No\.', re.IGNORECASE),  'Voucher Number'),
    (re.compile(r'\bFile\s*No\.', re.IGNORECASE),     'File Number'),
    (re.compile(r'\bTender\s*No\.', re.IGNORECASE),   'Tender Number'),
    (re.compile(r'\bContract\s*No\.', re.IGNORECASE), 'Contract Number'),
    (re.compile(r'\bWork\s*Order\s*No\.', re.IGNORECASE), 'Work Order Number'),
    # ---- Compound: Government titles & designations ----
    (re.compile(r'\bPvt\.?\s*Ltd\.?', re.IGNORECASE),  'Private Limited'),
    (re.compile(r'\bAddl\.?\s*', re.IGNORECASE),        'Additional '),
    (re.compile(r'\bAsst\.?\s+', re.IGNORECASE),        'Assistant '),
    (re.compile(r'\bDy\.?\s+', re.IGNORECASE),          'Deputy '),
    (re.compile(r'\bJt\.?\s+', re.IGNORECASE),          'Joint '),
    (re.compile(r'\bSupdt\.(?=\s|$)', re.IGNORECASE),   'Superintendent'),
    (re.compile(r'\bEngr\.(?=\s|$)', re.IGNORECASE),    'Engineer'),
    (re.compile(r'\bDist\.(?=\s|$)', re.IGNORECASE),    'District'),
    (re.compile(r'\bDiv\.(?=\s|$)', re.IGNORECASE),     'Division'),
    (re.compile(r'\bMunpl\.(?=\s|$)', re.IGNORECASE),   'Municipal'),
    (re.compile(r'\bCorpn\.(?=\s|$)', re.IGNORECASE),   'Corporation'),
    (re.compile(r'\bComm\.(?=\s|$)', re.IGNORECASE),    'Commissioner'),
    (re.compile(r'\bSecy\.(?=\s|$)', re.IGNORECASE),    'Secretary'),
    (re.compile(r'\bPrinc\.(?=\s|$)', re.IGNORECASE),   'Principal'),
    # ---- Standalone "No." or "No" (full segment = Number) ----
    (re.compile(r'^No\.?$', re.IGNORECASE),             'Number'),
    # ---- "No." inside larger text ----
    (re.compile(r'\bNo\.(?=\s|$)'),                     'Number'),
    # ---- Single-word abbreviations — general ----
    (re.compile(r'\bQty\.(?=\s|$)', re.IGNORECASE),     'Quantity'),
    (re.compile(r'\bAmt\.(?=\s|$)', re.IGNORECASE),     'Amount'),
    (re.compile(r'\bTel\.(?=\s|$)', re.IGNORECASE),     'Telephone'),
    (re.compile(r'\bDept\.(?=\s|$)', re.IGNORECASE),    'Department'),
    (re.compile(r'\bGovt\.(?=\s|$)', re.IGNORECASE),    'Government'),
    (re.compile(r'\bEst\.(?=\s|$)', re.IGNORECASE),     'Established'),
    (re.compile(r'\bVol\.(?=\s|$)', re.IGNORECASE),     'Volume'),
    (re.compile(r'\bFig\.(?=\s|$)', re.IGNORECASE),     'Figure'),
    (re.compile(r'\bApprox\.(?=\s|$)', re.IGNORECASE),  'Approximately'),
    (re.compile(r'\bMax\.(?=\s|$)', re.IGNORECASE),     'Maximum'),
    (re.compile(r'\bMin\.(?=\s|$)', re.IGNORECASE),     'Minimum'),
    (re.compile(r'\bAvg\.(?=\s|$)', re.IGNORECASE),     'Average'),
    (re.compile(r'\bOrg\.(?=\s|$)', re.IGNORECASE),     'Organisation'),
    (re.compile(r'\bAddr\.(?=\s|$)', re.IGNORECASE),    'Address'),
    (re.compile(r'\bDesig\.(?=\s|$)', re.IGNORECASE),   'Designation'),
    # ---- Government / RFP / work-order abbreviations ----
    (re.compile(r'\bSch\.(?=\s|$)', re.IGNORECASE),     'Schedule'),
    (re.compile(r'\bSpec\.(?=\s|$)', re.IGNORECASE),    'Specification'),
    (re.compile(r'\bEstd\.(?=\s|$)', re.IGNORECASE),    'Estimated'),
    (re.compile(r'\bRecd\.(?=\s|$)', re.IGNORECASE),    'Received'),
    (re.compile(r'\bAppd\.(?=\s|$)', re.IGNORECASE),    'Approved'),
    (re.compile(r'\bSanc\.(?=\s|$)', re.IGNORECASE),    'Sanctioned'),
    (re.compile(r'\bProc\.(?=\s|$)', re.IGNORECASE),    'Procurement'),
    (re.compile(r'\bReqd\.(?=\s|$)', re.IGNORECASE),    'Required'),
    (re.compile(r'\bInfra\.(?=\s|$)', re.IGNORECASE),   'Infrastructure'),
    (re.compile(r'\bMaint\.(?=\s|$)', re.IGNORECASE),   'Maintenance'),
    (re.compile(r'\bConstr\.(?=\s|$)', re.IGNORECASE),  'Construction'),
    (re.compile(r'\bExec\.(?=\s|$)', re.IGNORECASE),    'Executive'),
    (re.compile(r'\bTech\.(?=\s|$)', re.IGNORECASE),    'Technical'),
    (re.compile(r'\bFin\.(?=\s|$)', re.IGNORECASE),     'Financial'),
    (re.compile(r'\bAdmin\.(?=\s|$)', re.IGNORECASE),   'Administrative'),
    (re.compile(r'\bCorr\.(?=\s|$)', re.IGNORECASE),    'Correspondence'),
    (re.compile(r'\bEncl\.(?=\s|$)', re.IGNORECASE),    'Enclosure'),
    (re.compile(r'\bCirc\.(?=\s|$)', re.IGNORECASE),    'Circular'),
    (re.compile(r'\bNotif\.(?=\s|$)', re.IGNORECASE),   'Notification'),
    (re.compile(r'\bAmdt\.(?=\s|$)', re.IGNORECASE),    'Amendment'),
    (re.compile(r'\bCorrig\.(?=\s|$)', re.IGNORECASE),  'Corrigendum'),
    (re.compile(r'\bAddm\.(?=\s|$)', re.IGNORECASE),    'Addendum'),
    (re.compile(r'\bPrelim\.(?=\s|$)', re.IGNORECASE),  'Preliminary'),
    (re.compile(r'\bProvisn\.(?=\s|$)', re.IGNORECASE), 'Provisional'),
    (re.compile(r'\bRevn\.(?=\s|$)', re.IGNORECASE),    'Revision'),
    # ---- Financial abbreviations ----
    (re.compile(r'\bCr\.(?=\s|$)', re.IGNORECASE),      'Crore'),
    (re.compile(r'\bLacs\.?(?=\s|$)', re.IGNORECASE),   'Lakhs'),
    (re.compile(r'\bLakhs\.?(?=\s|$)', re.IGNORECASE),  'Lakhs'),
    (re.compile(r'\bp\.a\.(?=\s|$)', re.IGNORECASE),    'per annum'),
    (re.compile(r'\bw\.e\.f\.(?=\s|$)', re.IGNORECASE), 'with effect from'),
    (re.compile(r'\bvide\b', re.IGNORECASE),             'as per'),
    (re.compile(r'\bw\.r\.t\.(?=\s|$)', re.IGNORECASE), 'with respect to'),
    (re.compile(r'\bi\.e\.(?=\s|$)', re.IGNORECASE),    'that is'),
    (re.compile(r'\be\.g\.(?=\s|$)', re.IGNORECASE),    'for example'),
]


def _expand_abbreviations(text: str) -> str:
    """Expand common English abbreviations so Bhashini translates them correctly.

    Example: "Sr. No." → "Serial Number" so Bhashini produces "क्रमांक"
    instead of the incorrect "श्री नहीं" (honorific + negative).
    """
    result = text
    for pattern, replacement in _ABBREV_RULES:
        result = pattern.sub(replacement, result)
    return result.strip()


# ---------------------------------------------------------------------------
# Do-Not-Translate (DNT) terms — acronyms/abbreviations that STAY in English
# ---------------------------------------------------------------------------
# These are domain-specific acronyms commonly found in government RFPs,
# work orders, and official letters. They should NOT be translated to Hindi
# because they are universally understood in their English abbreviated form.
_DNT_TERMS = {
    # Government / regulatory bodies
    "CPWD", "PWD", "NHAI", "MoRTH", "MoHUA", "DRDO", "ISRO", "BIS", "IRC",
    "MORTH", "RDSO", "AAI", "NHPC", "NTPC", "ONGC", "SAIL", "HAL", "BEL",
    "BSNL", "MTNL", "RITES", "NBCC", "NPCC", "WAPCOS", "EIL", "MECON",
    # Procurement / tender terms
    "RFP", "RFQ", "NIT", "EOI", "LoA", "LoI", "EMD", "BG", "PBG", "SD",
    "BoQ", "BOQ", "SOR", "DSR", "GFR", "DPR", "EPC", "PMC", "PMU",
    "ICB", "NCB", "ITB", "ITT", "LCS", "QCBS", "CQS",
    "WO", "PO", "AO", "DO", "MOU", "MoU", "SLA", "TOR", "ToR",
    # Tax / financial
    "GST", "IGST", "CGST", "SGST", "TDS", "TCS", "PAN", "GSTIN", "ITR",
    "CIN", "DUNS", "MSME", "NSIC", "UDYAM",
    # Standards / quality
    "ISO", "QA", "QC", "QMS", "EMS", "OHSAS", "NABL", "FSSAI",
    # Engineering / technical
    "IPC", "IRC", "IS", "AS", "BS", "ASTM", "ACI", "AASHTO", "FIDIC",
    "RCC", "PSC", "PCC", "WMM", "DBM", "BC", "SDBC", "GSB", "WBM",
    "FRL", "MFL", "HFL", "MWL", "TWL", "SWL", "GL", "RL", "TBM",
    "BOD", "COD", "MLD", "KLD", "STP", "WTP", "ETP", "SCADA",
    "AC", "DC", "HT", "LT", "MVA", "KVA", "KW", "MW", "HP",
    "HVAC", "MEP", "CCTV", "PA", "UPS", "DG", "AMC", "CMC",
    # IT
    "IT", "ICT", "ERP", "SAP", "GIS", "GPS", "DGPS", "CAD", "BIM",
    # Units (keep as-is)
    "km", "Km", "KM", "m", "mm", "cm", "sqm", "cum", "RMT", "Rmt",
    "MT", "kg", "Kg", "KG", "nos", "Nos", "NOS", "LS", "ltr", "Ltr",
    # Misc common
    "OEM", "JV", "SPV", "PPP", "BOT", "BOOT", "DBOT", "DBFOT",
    "ID", "PIN", "ATM", "RTI", "PIL", "FIR", "IPC", "CrPC", "CPC",
    "Ltd", "LLP", "Inc", "Co", "Corp",
    "CV", "CEO", "MD", "GM", "AGM", "DGM", "SE", "EE", "AE", "AEE", "JE",
    "SDO", "XEN",
    "NA", "NIL", "TBD", "TBA", "FAQ",
    "PDF", "DOCX", "XLSX",
}

# Pre-compile a regex pattern matching any DNT term as a whole word
# Sort by length descending so longer matches take priority (e.g. "IGST" before "GST")
_DNT_SORTED = sorted(_DNT_TERMS, key=len, reverse=True)
_DNT_PATTERN = re.compile(
    r'\b(' + '|'.join(re.escape(t) for t in _DNT_SORTED) + r')\b'
)
_DNT_MARKER_RE = re.compile(r'◊([^◊]+)◊')

# ---------------------------------------------------------------------------
# Inline protection — ordinals, month names, and date expressions
# These stay in English even when embedded in larger translatable text.
# Pattern priority: most specific (longest) first; re.sub consumes matches
# left-to-right so earlier alternatives win at any given position.
# ---------------------------------------------------------------------------
_MONTH_FULL = r'(?:January|February|March|April|May|June|July|August|September|October|November|December)'
_MONTH_SAFE = r'(?:January|February|March|April|June|July|August|September|October|November|December)'  # excludes "May" (ambiguous verb)

_INLINE_PROTECT_RE = re.compile(
    r'\b('
    # Full date: "16th April 2024", "1 April 2024"
    + r'\d{1,2}(?:st|nd|rd|th)?\s+' + _MONTH_FULL + r'[\s,]*\d{2,4}'
    + r'|'
    # Full date reverse: "April 16, 2024"
    + _MONTH_FULL + r'[\s,]+\d{1,2}(?:st|nd|rd|th)?[\s,]*\d{2,4}'
    + r'|'
    # Ordinal + month: "16th April"
    + r'\d{1,2}(?:st|nd|rd|th)\s+' + _MONTH_FULL
    + r'|'
    # Month + year: "April 2024"
    + _MONTH_FULL + r'[\s,]+\d{4}'
    + r'|'
    # Ordinal numbers: "16th", "1st", "22nd"
    + r'\d+(?:st|nd|rd|th)'
    + r'|'
    # Standalone month names (excludes "May" to avoid verb conflict)
    + _MONTH_SAFE
    + r')\b',
    re.IGNORECASE,
)


def _protect_terms(text: str) -> str:
    """Wrap DNT terms, dates, ordinals, and month names with ◊ markers.

    Two-pass approach:
    1. Protect dates/ordinals/months (longest match first via alternation)
    2. Protect DNT acronyms (skip terms already inside ◊ markers)
    """
    # Pass 1: dates, ordinals, month names
    result = _INLINE_PROTECT_RE.sub(lambda m: f'◊{m.group(0)}◊', text)
    # Pass 2: DNT acronyms — skip if already inside a ◊...◊ block
    def _dnt_wrap(m):
        prefix = result[:m.start()]
        if prefix.count('◊') % 2 == 1:
            return m.group(0)  # inside a marker, skip
        return f'◊{m.group(1)}◊'
    result = _DNT_PATTERN.sub(_dnt_wrap, result)
    return result


def _restore_terms(text: str) -> str:
    """Strip ◊ markers from translated text, restoring original English terms.

    Also handles common Bhashini behaviours:
    - Markers might get spaces inserted: ◊ EMD ◊ → EMD
    - Markers might be partially translated: strip leftover ◊
    """
    # First: restore properly marked terms
    result = _DNT_MARKER_RE.sub(lambda m: m.group(1).strip(), text)
    # Clean any orphaned ◊ characters
    result = result.replace('◊', '')
    return result.strip()


# ---------------------------------------------------------------------------
# Bhashini Translation
# ---------------------------------------------------------------------------
def _bhashini_request_with_retry(payload: dict) -> dict:
    headers = {
        "Content-Type": "application/json",
        "userID": BHASHINI_USER_ID,
        "ulcaApiKey": BHASHINI_API_KEY,
        "Authorization": BHASHINI_INFERENCE_API_KEY,
    }
    last_exc = None
    for attempt in range(MAX_RETRIES):
        t0 = time.time()
        try:
            resp = requests.post(BHASHINI_BASE_URL, json=payload, headers=headers, timeout=BHASHINI_TIMEOUT)
            elapsed = time.time() - t0
            resp.raise_for_status()
            logger.debug("  Bhashini API responded in %.1fs (HTTP %d)", elapsed, resp.status_code)
            return resp.json()
        except requests.exceptions.RequestException as exc:
            elapsed = time.time() - t0
            last_exc = exc
            wait = min(2 ** attempt, 4)  # cap backoff at 4s
            logger.warning("  Bhashini attempt %d/%d failed after %.1fs: %s", attempt+1, MAX_RETRIES, elapsed, type(exc).__name__)
            if attempt < MAX_RETRIES - 1:
                time.sleep(wait)
    raise TranslationError(f"Bhashini API failed after {MAX_RETRIES} attempts: {last_exc}")


def translate_texts_bhashini(texts: List[str], src_lang: str = "en", tgt_lang: str = "hi") -> List[str]:
    if not texts:
        return []

    indexed = [(i, t) for i, t in enumerate(texts) if t.strip()]
    if not indexed:
        return [""] * len(texts)

    payload = {
        "pipelineTasks": [{
            "taskType": "translation",
            "config": {
                "language": {"sourceLanguage": src_lang, "targetLanguage": tgt_lang},
                "serviceId": "ai4bharat/indictrans-v2-all-gpu--t4",
            },
        }],
        "inputData": {"input": [{"source": t} for _, t in indexed]},
    }

    try:
        data = _bhashini_request_with_retry(payload)
        outputs = data.get("pipelineResponse", [{}])[0].get("output", [])
        translated_map: Dict[int, str] = {}
        for idx_pair, out in zip(indexed, outputs):
            translated_map[idx_pair[0]] = out.get("target", idx_pair[1])
        return [translated_map.get(i, texts[i] if texts[i].strip() else "") for i in range(len(texts))]
    except TranslationError:
        raise
    except Exception as exc:
        logger.error("Bhashini parse error: %s", exc)
        return list(texts)


# ---------------------------------------------------------------------------
# LLM Refinement — fast-fail if LLM not available
# ---------------------------------------------------------------------------
def llm_refine_translations(originals: List[str], translations: List[str], context: str = "") -> List[str]:
    if not originals:
        return translations

    # Fast-fail: don't even try if LLM is unreachable
    if not _check_llm_available():
        logger.info("  LLM unavailable — skipping refinement, using Bhashini output directly")
        return translations

    refined = list(translations)
    total_batches = (len(originals) + LLM_BATCH_SIZE - 1) // LLM_BATCH_SIZE

    try:
        import httpx
        # Hard timeout per request — no OpenAI SDK internal retries
        http_client = httpx.Client(timeout=httpx.Timeout(LLM_TIMEOUT, connect=5.0))
        client = OpenAI(base_url=LLM_BASE_URL, api_key="not-needed", http_client=http_client, max_retries=0)

        for batch_num, batch_start in enumerate(range(0, len(originals), LLM_BATCH_SIZE)):
            batch_end = min(batch_start + LLM_BATCH_SIZE, len(originals))
            batch_orig = originals[batch_start:batch_end]
            batch_trans = translations[batch_start:batch_end]

            # Government/RFP-aware refinement prompt
            prompt = (
                "You are refining Hindi translations of government RFPs, work orders, and official letters.\n"
                "Rules:\n"
                "1. Keep all abbreviations and acronyms in English (e.g. GST, NIT, EMD, BoQ, IPC, ISO, BIS, CPWD, PWD, RFP, EPC, DPR).\n"
                "2. Keep all proper nouns, organisation names, and brand names in English.\n"
                "3. Keep numbers, dates, reference numbers, and codes exactly as they are.\n"
                "4. The Hindi must read naturally and make sense to a Hindi-speaking government official — do NOT translate word-by-word.\n"
                "5. Preserve any units of measurement in English (km, sqm, MT, nos, etc.).\n"
                "6. Output ONLY refined Hindi, one per line, same order as input. No numbering, no explanations.\n\n"
            )
            for orig, trans in zip(batch_orig, batch_trans):
                prompt += f"{orig} ||| {trans}\n"

            t0 = time.time()
            try:
                resp = client.chat.completions.create(
                    model=LLM_MODEL,
                    messages=[{"role": "user", "content": prompt}],
                    temperature=0.2,
                    max_tokens=2048,
                )
                elapsed = time.time() - t0
                lines = resp.choices[0].message.content.strip().split("\n")
                cleaned = [re.sub(r"^\d+[\.\)]\s*", "", l).strip() for l in lines if l.strip()]

                if len(cleaned) == len(batch_trans):
                    for i, text in enumerate(cleaned):
                        refined[batch_start + i] = text
                    logger.info("  LLM batch %d/%d refined %d segments in %.1fs", batch_num+1, total_batches, len(cleaned), elapsed)
                else:
                    logger.warning("  LLM batch %d/%d returned %d lines (expected %d) — skipped", batch_num+1, total_batches, len(cleaned), len(batch_trans))
            except Exception as exc:
                elapsed = time.time() - t0
                logger.warning("  LLM batch %d/%d failed after %.1fs: %s — skipped", batch_num+1, total_batches, elapsed, type(exc).__name__)

        http_client.close()
        return refined
    except Exception as exc:
        logger.warning("LLM refinement skipped: %s", exc)
        return translations


# ---------------------------------------------------------------------------
# OCR — fast-fail if LLM not available
# ---------------------------------------------------------------------------
def ocr_extract_text(image_bytes: bytes) -> str:
    if not ENABLE_OCR or not _check_llm_available():
        return ""

    try:
        img = Image.open(io.BytesIO(image_bytes))
        if img.size[0] < 50 or img.size[1] < 50:
            return ""
    except Exception:
        pass

    t0 = time.time()
    try:
        import httpx
        http_client = httpx.Client(timeout=httpx.Timeout(OCR_TIMEOUT, connect=3.0))
        client = OpenAI(base_url=LLM_BASE_URL, api_key="not-needed", http_client=http_client, max_retries=0)
        b64 = base64.b64encode(image_bytes).decode()
        resp = client.chat.completions.create(
            model=OCR_MODEL,
            messages=[{"role": "user", "content": [
                {"type": "text", "text": "Extract all text from this image. Return only the raw text."},
                {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
            ]}],
            max_tokens=2048,
        )
        http_client.close()
        result = resp.choices[0].message.content.strip()
        logger.debug("  OCR extracted %d chars in %.1fs", len(result), time.time()-t0)
        return result
    except Exception as exc:
        logger.warning("  OCR failed after %.1fs: %s", time.time()-t0, type(exc).__name__)
        return ""


# ---------------------------------------------------------------------------
# DOCX Processing
# ---------------------------------------------------------------------------
def _collect_docx_texts(doc: Document) -> List[Dict[str, Any]]:
    segments: List[Dict[str, Any]] = []

    def _proc_para(para, location, table_id=None, row=None, col=None):
        for run in para.runs:
            if run.text.strip():
                segments.append({
                    "type": "run", "text": run.text, "location": location,
                    "table_id": table_id, "row": row, "col": col,
                    "bold": run.bold, "italic": run.italic,
                    "font_size": run.font.size, "font_name": run.font.name,
                    "alignment": para.alignment,
                })

    for para in doc.paragraphs:
        _proc_para(para, "body")

    def _proc_table(table, t_idx):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                for para in cell.paragraphs:
                    _proc_para(para, "table", table_id=t_idx, row=r_idx, col=c_idx)
                for nt in cell.tables:
                    _proc_table(nt, t_idx)

    for t_idx, table in enumerate(doc.tables):
        _proc_table(table, t_idx)

    for section in doc.sections:
        if section.header:
            for para in section.header.paragraphs:
                _proc_para(para, "header")
        if section.footer:
            for para in section.footer.paragraphs:
                _proc_para(para, "footer")

    return segments


def parse_docx(filepath: str) -> Tuple[Document, List[Dict[str, Any]]]:
    try:
        doc = Document(filepath)
        segments = _collect_docx_texts(doc)
        return doc, segments
    except Exception as exc:
        raise ParseError(f"DOCX parse failed: {exc}") from exc


def reconstruct_docx(doc, segments, translations, output_path):
    seg_idx = 0

    def _inject(para):
        nonlocal seg_idx
        for run in para.runs:
            if run.text.strip() and seg_idx < len(translations):
                hindi = translations[seg_idx]
                run.text = hindi
                # Set Devanagari-compatible font for Hindi text
                # but keep original font size to preserve layout
                run.font.name = "Nirmala UI"
                rPr = run._element.get_or_add_rPr()
                rFonts = rPr.find(qn("w:rFonts"))
                if rFonts is None:
                    rFonts = run._element.makeelement(qn("w:rFonts"), {})
                    rPr.insert(0, rFonts)
                rFonts.set(qn("w:cs"), "Nirmala UI")
                seg_idx += 1

    for para in doc.paragraphs:
        _inject(para)

    def _inject_table(table):
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    _inject(para)
                for nt in cell.tables:
                    _inject_table(nt)

    for table in doc.tables:
        _inject_table(table)

    for section in doc.sections:
        if section.header:
            for para in section.header.paragraphs:
                _inject(para)
        if section.footer:
            for para in section.footer.paragraphs:
                _inject(para)

    doc.save(output_path)
    logger.info("  DOCX saved → %s", Path(output_path).name)


# ---------------------------------------------------------------------------
# XLSX Processing
# ---------------------------------------------------------------------------
def parse_xlsx(filepath: str) -> Tuple[Any, List[Dict[str, Any]]]:
    try:
        wb = load_workbook(filepath)
        segments: List[Dict[str, Any]] = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            merged_ranges = list(ws.merged_cells.ranges)
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.strip():
                        if str(cell.value).startswith("="):
                            continue
                        is_anchor = True
                        for mr in merged_ranges:
                            if cell.coordinate in mr and cell.coordinate != str(mr).split(":")[0]:
                                is_anchor = False
                                break
                        if not is_anchor:
                            continue
                        segments.append({
                            "type": "cell", "text": cell.value, "sheet": sheet_name,
                            "coordinate": cell.coordinate, "row": cell.row, "col": cell.column,
                            "font_size": cell.font.size if cell.font else None,
                            "bold": cell.font.bold if cell.font else None,
                            "horizontal_alignment": cell.alignment.horizontal if cell.alignment else None,
                            "vertical_alignment": cell.alignment.vertical if cell.alignment else None,
                        })
        return wb, segments
    except Exception as exc:
        raise ParseError(f"XLSX parse failed: {exc}") from exc


def reconstruct_xlsx(wb, segments, translations, output_path):
    for i, seg in enumerate(segments):
        if i >= len(translations):
            break
        ws = wb[seg["sheet"]]
        cell = ws[seg["coordinate"]]
        hindi = translations[i]
        cell.value = hindi
        # Preserve original alignment (horizontal, vertical) and add text wrapping
        # so the translated cell looks identical to the original layout
        h_align = seg.get("horizontal_alignment")
        v_align = seg.get("vertical_alignment")
        if cell.alignment:
            cell.alignment = cell.alignment.copy(
                wrap_text=True,
                horizontal=h_align or cell.alignment.horizontal,
                vertical=v_align or cell.alignment.vertical,
            )
        else:
            cell.alignment = XlAlignment(
                wrap_text=True,
                horizontal=h_align or "general",
                vertical=v_align or "bottom",
            )
        # Set Devanagari font but keep original size to preserve layout
        if cell.font:
            cell.font = cell.font.copy(name="Nirmala UI")
    wb.save(output_path)
    logger.info("  XLSX saved → %s", Path(output_path).name)


# ---------------------------------------------------------------------------
# PDF Processing
# ---------------------------------------------------------------------------
def parse_pdf(filepath: str) -> Tuple[fitz.Document, List[Dict[str, Any]]]:
    try:
        doc = fitz.open(filepath)
        segments: List[Dict[str, Any]] = []
        ocr_available = False  # Skip OCR for speed; enable via ENABLE_OCR + running LLM

        for page_num in range(len(doc)):
            page = doc[page_num]
            blocks = page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE)["blocks"]
            page_segs = 0
            for b_idx, block in enumerate(blocks):
                if block["type"] == 0:
                    for l_idx, line in enumerate(block.get("lines", [])):
                        for s_idx, span in enumerate(line.get("spans", [])):
                            text = span.get("text", "").strip()
                            if text:
                                # Detect alignment from span position relative to page
                                page_width = page.rect.width
                                sb = span["bbox"]  # (x0, y0, x1, y1)
                                span_center = (sb[0] + sb[2]) / 2
                                span_width = sb[2] - sb[0]
                                left_margin = sb[0]
                                right_margin = page_width - sb[2]
                                # Heuristic: centered if both margins are similar
                                if page_width > 0 and span_width < page_width * 0.8:
                                    margin_ratio = min(left_margin, right_margin) / max(left_margin, right_margin) if max(left_margin, right_margin) > 10 else 0
                                    if margin_ratio > 0.7 and left_margin > 30:
                                        text_align = "center"
                                    elif right_margin < 20 and left_margin > 50:
                                        text_align = "right"
                                    else:
                                        text_align = "left"
                                else:
                                    text_align = "left"
                                segments.append({
                                    "type": "pdf_span", "text": text, "page": page_num,
                                    "block": b_idx, "line": l_idx, "span": s_idx,
                                    "bbox": span["bbox"], "font_size": span.get("size", 12),
                                    "font_name": span.get("font", ""), "color": span.get("color", 0),
                                    "alignment": text_align,
                                })
                                page_segs += 1
                elif block["type"] == 1 and ocr_available:
                    img_bbox = block["bbox"]
                    w, h = img_bbox[2] - img_bbox[0], img_bbox[3] - img_bbox[1]
                    if w < 50 or h < 50:
                        continue
                    try:
                        pix = page.get_pixmap(clip=fitz.Rect(img_bbox), dpi=200)
                        ocr_text = ocr_extract_text(pix.tobytes("png"))
                        if ocr_text.strip():
                            segments.append({
                                "type": "pdf_ocr", "text": ocr_text, "page": page_num,
                                "block": b_idx, "bbox": list(img_bbox),
                                "font_size": 10, "font_name": "", "color": 0,
                            })
                            page_segs += 1
                    except Exception as exc:
                        logger.warning("  OCR block failed on page %d: %s", page_num, exc)
            logger.debug("  Page %d/%d: %d text segments", page_num+1, len(doc), page_segs)

        return doc, segments
    except ParseError:
        raise
    except Exception as exc:
        raise ParseError(f"PDF parse failed: {exc}") from exc


def reconstruct_pdf(original_path, segments, translations, output_path):
    _ensure_hindi_font()
    src = fitz.open(original_path)
    out_doc = fitz.open()

    # Find a working Devanagari font for PyMuPDF
    font_path = _hindi_font_path
    if not font_path:
        for candidate in [
            "C:/Windows/Fonts/Nirmala.ttc",
            "C:/Windows/Fonts/ARIALUNI.TTF",
            "C:/Windows/Fonts/Nirmala.ttf",
        ]:
            if os.path.exists(candidate):
                font_path = candidate
                break

    if font_path:
        logger.info("  PDF reconstruction using font: %s", Path(font_path).name)
    else:
        logger.warning("  No Devanagari font — Hindi text may not render")

    pages_data: Dict[int, List[Tuple[Dict, str]]] = {}
    for seg, trans in zip(segments, translations):
        pages_data.setdefault(seg.get("page", 0), []).append((seg, trans))

    for page_num in range(len(src)):
        out_doc.insert_pdf(src, from_page=page_num, to_page=page_num)
        out_page = out_doc[page_num]

        if page_num in pages_data:
            for seg, hindi_text in pages_data[page_num]:
                bbox = seg.get("bbox")
                if not bbox:
                    continue

                # Skip unchanged segments — preserves original font/rendering
                # for dates, numbers, codes
                if hindi_text == seg["text"]:
                    continue

                # For empty translations (stripped ordinal suffixes like "th"),
                # white-box only to hide the original text, but don't insert new text
                if not hindi_text.strip():
                    blank_rect = fitz.Rect(bbox[0]-1, bbox[1]-1, bbox[2]+1, bbox[3]+1)
                    shape = out_page.new_shape()
                    shape.draw_rect(blank_rect)
                    shape.finish(color=(1,1,1), fill=(1,1,1))
                    shape.commit()
                    continue

                orig_size = seg.get("font_size", 12)
                pad = max(2, orig_size * 0.15)
                orig_len = len(seg["text"])
                new_len = len(hindi_text)

                # Rect stays within original bbox — never expand horizontally
                # to avoid covering adjacent spans (dates, numbers, etc.)
                rect = fitz.Rect(
                    bbox[0] - pad,
                    bbox[1] - pad,
                    bbox[2] + pad,
                    bbox[3] + pad + orig_size * 0.2,  # extra bottom for Devanagari
                )

                # Scale font to fit within original width
                font_size = orig_size
                if new_len > orig_len * 1.2 and orig_len > 0:
                    font_size = max(orig_size * max(orig_len / new_len, 0.6), 6)

                # White-box original text
                shape = out_page.new_shape()
                shape.draw_rect(rect)
                shape.finish(color=(1,1,1), fill=(1,1,1))
                shape.commit()

                # Insert Hindi text
                try:
                    # Determine text alignment from parsed segment
                    seg_align = seg.get("alignment", "left")
                    if seg_align == "center":
                        fitz_align = fitz.TEXT_ALIGN_CENTER
                    elif seg_align == "right":
                        fitz_align = fitz.TEXT_ALIGN_RIGHT
                    else:
                        fitz_align = fitz.TEXT_ALIGN_LEFT

                    if font_path:
                        rc = out_page.insert_textbox(
                            rect, hindi_text, fontsize=font_size,
                            fontname="hindi", fontfile=font_path,
                            align=fitz_align,
                        )
                        # If text didn't fit, try progressively smaller font
                        # Do NOT expand white box — that covers adjacent content
                        if rc < 0:
                            for scale in [0.8, 0.65, 0.5]:
                                smaller = max(font_size * scale, 5)
                                # Use slightly taller rect for wrapping
                                tall_rect = fitz.Rect(
                                    rect.x0, rect.y0,
                                    rect.x1,
                                    rect.y1 + orig_size * 0.5,
                                )
                                rc2 = out_page.insert_textbox(
                                    tall_rect, hindi_text, fontsize=smaller,
                                    fontname="hindi", fontfile=font_path,
                                    align=fitz_align,
                                )
                                if rc2 >= 0:
                                    break
                    else:
                        out_page.insert_textbox(
                            rect, hindi_text, fontsize=font_size,
                            fontname="helv", align=fitz_align,
                        )
                except Exception as exc:
                    logger.debug("  textbox insert failed for segment: %s", exc)
                    try:
                        if font_path:
                            out_page.insert_text(
                                (rect.x0, rect.y0 + font_size), hindi_text,
                                fontsize=font_size, fontname="hindi", fontfile=font_path,
                            )
                        else:
                            out_page.insert_text(
                                (rect.x0, rect.y0 + font_size), hindi_text,
                                fontsize=font_size, fontname="helv",
                            )
                    except Exception:
                        pass

    out_doc.save(output_path)
    out_doc.close()
    src.close()
    logger.info("  PDF saved → %s", Path(output_path).name)


# ---------------------------------------------------------------------------
# Preview renderers
# ---------------------------------------------------------------------------
def render_pdf_pages(filepath: str, dpi: int = 150) -> List[str]:
    doc = fitz.open(filepath)
    paths = []
    base, stem = Path(filepath).parent, Path(filepath).stem
    for i in range(len(doc)):
        p = str(base / f"{stem}_page_{i}.png")
        if not os.path.exists(p):
            doc[i].get_pixmap(dpi=dpi).save(p)
        paths.append(p)
    doc.close()
    return paths

def render_docx_preview(filepath: str) -> List[str]:
    try:
        doc = fitz.open(filepath)
        paths = []
        base, stem = Path(filepath).parent, Path(filepath).stem
        for i in range(len(doc)):
            p = str(base / f"{stem}_preview_{i}.png")
            if not os.path.exists(p):
                doc[i].get_pixmap(dpi=150).save(p)
            paths.append(p)
        doc.close()
        return paths
    except Exception:
        return _text_preview_image(filepath)

def render_xlsx_preview(filepath: str) -> List[str]:
    return _text_preview_image(filepath)

def _text_preview_image(filepath: str) -> List[str]:
    from PIL import ImageDraw, ImageFont
    img = Image.new("RGB", (800, 1100), "white")
    draw = ImageDraw.Draw(img)
    # Use a Devanagari-capable font for Hindi text
    font = None
    for font_candidate in [
        "C:/Windows/Fonts/Nirmala.ttc",
        "C:/Windows/Fonts/ARIALUNI.TTF",
        "C:/Windows/Fonts/arial.ttf",
    ]:
        try:
            font = ImageFont.truetype(font_candidate, 14)
            break
        except Exception:
            continue
    if font is None:
        font = ImageFont.load_default()

    ext = Path(filepath).suffix.lower()
    lines = []
    if ext == ".docx":
        doc = Document(filepath)
        for para in doc.paragraphs:
            lines.append(para.text)
        for table in doc.tables:
            for row in table.rows:
                lines.append(" | ".join(c.text for c in row.cells))
    elif ext == ".xlsx":
        wb = load_workbook(filepath, data_only=True)
        for sheet in wb.sheetnames:
            lines.append(f"--- {sheet} ---")
            for row in wb[sheet].iter_rows(max_row=50, values_only=True):
                lines.append(" | ".join(str(c) if c else "" for c in row))
    else:
        lines = [f"No preview for {ext}"]

    y = 20
    for line in lines[:70]:
        draw.text((20, y), line[:120], fill="black", font=font)
        y += 16
        if y > 1060:
            break

    p = str(Path(filepath).parent / f"{Path(filepath).stem}_preview_0.png")
    img.save(p)
    return [p]


# ---------------------------------------------------------------------------
# TranslationJob — orchestrator with verbose logging
# ---------------------------------------------------------------------------
class TranslationJob:
    def __init__(self, session_id: str, original_filename: str, file_bytes: bytes):
        self.session_id = session_id
        self.original_filename = original_filename
        self.ext = Path(original_filename).suffix.lower()
        self.sdir = session_dir(session_id)
        self.sdir.mkdir(parents=True, exist_ok=True)

        self.original_path = str(self.sdir / f"original{self.ext}")
        with open(self.original_path, "wb") as f:
            f.write(file_bytes)

        self.translated_path: Optional[str] = None
        self.segments: List[Dict[str, Any]] = []
        self.translations: List[str] = []
        self.status = "uploaded"
        self.progress = 0.0
        self.error: Optional[str] = None
        self.cancelled = False
        self.created_at = time.time()
        self.completed_at: Optional[float] = None
        self._doc_obj = None

        logger.info("JOB [%s] Created — file: %s (%s, %.1f KB)",
                     session_id, original_filename, self.ext, len(file_bytes)/1024)

    def to_dict(self):
        elapsed = None
        if self.completed_at:
            elapsed = round(self.completed_at - self.created_at, 1)
        elif self.status not in ("uploaded",):
            elapsed = round(time.time() - self.created_at, 1)
        return {
            "session_id": self.session_id, "filename": self.original_filename,
            "ext": self.ext, "status": self.status, "progress": self.progress,
            "error": self.error, "segment_count": len(self.segments),
            "elapsed_seconds": elapsed,
        }

    def _check_cancelled(self):
        if self.cancelled:
            self.status = "cancelled"
            raise InterruptedError("Cancelled")

    # ---- Phase 1: Parse ----
    def parse(self):
        self.status = "parsing"
        self.progress = 0.1
        t0 = time.time()
        logger.info("JOB [%s] ▶ PHASE 1: Parsing %s...", self.session_id, self.ext.upper())
        try:
            if self.ext == ".docx":
                self._doc_obj, self.segments = parse_docx(self.original_path)
            elif self.ext == ".xlsx":
                self._doc_obj, self.segments = parse_xlsx(self.original_path)
            elif self.ext == ".pdf":
                self._doc_obj, self.segments = parse_pdf(self.original_path)
            else:
                raise ParseError(f"Unsupported: {self.ext}")
            self.progress = 0.3
            logger.info("JOB [%s] ✓ Parsed %d segments in %.1fs",
                         self.session_id, len(self.segments), time.time()-t0)
        except Exception as exc:
            self.status = "error"
            self.error = str(exc)
            logger.error("JOB [%s] ✗ Parse FAILED: %s", self.session_id, exc)
            raise

    # ---- Phase 2: Translate ----
    def translate(self):
        self._check_cancelled()
        self.status = "translating"
        self.progress = 0.35
        t0 = time.time()
        texts = [seg["text"] for seg in self.segments]
        total = len(texts)
        logger.info("JOB [%s] ▶ PHASE 2: Translating %d segments...", self.session_id, total)

        if not texts:
            self.translations = []
            self.progress = 0.7
            logger.info("JOB [%s] ✓ Nothing to translate (0 segments)", self.session_id)
            return

        # --- Filter: only translate real English prose, keep dates/numbers/codes as-is ---
        translate_flags = [_should_translate(t) for t in texts]
        trans_indices = [i for i, flag in enumerate(translate_flags) if flag]
        translatable_texts = [texts[i] for i in trans_indices]
        skip_count = total - len(translatable_texts)

        logger.info("JOB [%s]   %d translatable, %d kept as-is (dates/numbers/codes)",
                     self.session_id, len(translatable_texts), skip_count)

        # Expand abbreviations so Bhashini gets full words for correct translation
        # e.g. "Sr. No." → "Serial Number" → "क्रमांक" (not "श्री नहीं")
        translatable_texts = [_expand_abbreviations(t) for t in translatable_texts]

        # Protect do-not-translate terms (acronyms like GST, NIT, EMD) with ◊ markers
        # so Bhashini doesn't garble them; markers are stripped post-translation
        translatable_texts = [_protect_terms(t) for t in translatable_texts]

        # Start with originals — non-translatable segments stay untouched
        all_translations = list(texts)

        if not translatable_texts:
            self.translations = all_translations
            self.progress = 0.7
            logger.info("JOB [%s] ✓ No translatable text found", self.session_id)
            return

        # --- Bhashini batches (only translatable texts) ---
        num_batches = (len(translatable_texts) + BHASHINI_BATCH_SIZE - 1) // BHASHINI_BATCH_SIZE
        translated_so_far = 0

        for batch_num, batch_start in enumerate(range(0, len(translatable_texts), BHASHINI_BATCH_SIZE)):
            self._check_cancelled()
            batch_end = min(batch_start + BHASHINI_BATCH_SIZE, len(translatable_texts))
            batch = translatable_texts[batch_start:batch_end]
            bt0 = time.time()
            logger.info("JOB [%s]   Bhashini batch %d/%d (%d texts)...",
                         self.session_id, batch_num+1, num_batches, len(batch))
            try:
                translated = translate_texts_bhashini(batch)
                logger.info("JOB [%s]   ✓ Batch %d/%d done in %.1fs",
                             self.session_id, batch_num+1, num_batches, time.time()-bt0)
            except TranslationError as exc:
                logger.error("JOB [%s]   ✗ Batch %d/%d FAILED (%.1fs) — using originals: %s",
                              self.session_id, batch_num+1, num_batches, time.time()-bt0, exc)
                translated = list(batch)

            # Map translated texts back to their original positions
            # Restore any ◊-protected English terms that Bhashini may have mangled
            for j, trans_text in enumerate(translated):
                orig_idx = trans_indices[batch_start + j]
                all_translations[orig_idx] = _restore_terms(trans_text)

            translated_so_far += len(batch)
            self.progress = 0.35 + 0.35 * (translated_so_far / len(translatable_texts))

        bhashini_time = time.time() - t0
        logger.info("JOB [%s]   Bhashini total: %.1fs for %d translatable segments (of %d total)",
                     self.session_id, bhashini_time, len(translatable_texts), total)

        # Post-process translations for government document quality
        _ord_suffix_only = re.compile(r'^(?:st|nd|rd|th)$', re.IGNORECASE)
        _ord_in_text = re.compile(r'(\d+)(?:st|nd|rd|th)\b', re.IGNORECASE)
        _hindi_ord_suffix = re.compile(r'(\d+)(?:वां|वीं|वाँ|वें|वी|वा)\b')

        # Hindi month names → English (Bhashini often ignores ◊ markers)
        _hindi_months = [
            ('जनवरी', 'January'), ('फ़रवरी', 'February'), ('फरवरी', 'February'),
            ('मार्च', 'March'), ('अप्रैल', 'April'), ('मई', 'May'),
            ('जून', 'June'), ('जुलाई', 'July'), ('अगस्त', 'August'),
            ('सितंबर', 'September'), ('सितम्बर', 'September'),
            ('अक्टूबर', 'October'), ('अक्तूबर', 'October'),
            ('नवंबर', 'November'), ('नवम्बर', 'November'),
            ('दिसंबर', 'December'), ('दिसम्बर', 'December'),
        ]

        for i, t in enumerate(all_translations):
            if _ord_suffix_only.match(t.strip()):
                all_translations[i] = ''  # Remove standalone ordinal suffixes
                continue
            result = t
            # Strip English ordinal suffixes: "16th" → "16"
            result = _ord_in_text.sub(r'\1', result)
            # Strip Hindi ordinal suffixes: "16वीं" → "16"
            result = _hindi_ord_suffix.sub(r'\1', result)
            # Replace Hindi month names back to English
            for hindi, english in _hindi_months:
                result = result.replace(hindi, english)
            all_translations[i] = result

        self.translations = all_translations
        self.progress = 0.7
        logger.info("JOB [%s] ✓ Translation complete: %d segments in %.1fs",
                     self.session_id, len(self.translations), time.time()-t0)

    # ---- Phase 3: Reconstruct ----
    def reconstruct(self):
        self._check_cancelled()
        self.status = "reconstructing"
        self.progress = 0.75
        t0 = time.time()
        logger.info("JOB [%s] ▶ PHASE 3: Reconstructing %s...", self.session_id, self.ext.upper())

        try:
            self.translated_path = str(self.sdir / f"translated{self.ext}")

            if self.ext == ".docx":
                reconstruct_docx(self._doc_obj, self.segments, self.translations, self.translated_path)
            elif self.ext == ".xlsx":
                reconstruct_xlsx(self._doc_obj, self.segments, self.translations, self.translated_path)
            elif self.ext == ".pdf":
                reconstruct_pdf(self.original_path, self.segments, self.translations, self.translated_path)

            self.progress = 1.0
            self.status = "done"
            self.completed_at = time.time()
            total_time = self.completed_at - self.created_at
            logger.info("JOB [%s] ✓ DONE — total pipeline: %.1fs", self.session_id, total_time)
            logger.info("=" * 60)
        except Exception as exc:
            self.status = "error"
            self.error = str(exc)
            logger.error("JOB [%s] ✗ Reconstruction FAILED: %s", self.session_id, exc)
            raise

    # ---- Full pipeline ----
    def run_pipeline(self):
        logger.info("=" * 60)
        logger.info("JOB [%s] ▶ PIPELINE START — %s", self.session_id, self.original_filename)
        logger.info("=" * 60)
        # Re-check connectivity (don't use stale cached result)
        _check_bhashini_available(force=True)
        try:
            self.parse()
            self.translate()
            self.reconstruct()
        except InterruptedError:
            logger.info("JOB [%s] — Cancelled by user", self.session_id)
        except Exception as exc:
            self.error = str(exc)
            logger.error("JOB [%s] ✗ PIPELINE FAILED: %s", self.session_id, exc)

    # ---- Previews ----
    def get_original_previews(self) -> List[str]:
        if self.ext == ".pdf":   return render_pdf_pages(self.original_path)
        if self.ext == ".docx":  return render_docx_preview(self.original_path)
        if self.ext == ".xlsx":  return render_xlsx_preview(self.original_path)
        return []

    def get_translated_previews(self) -> List[str]:
        if not self.translated_path or not os.path.exists(self.translated_path):
            return []
        if self.ext == ".pdf":   return render_pdf_pages(self.translated_path)
        if self.ext == ".docx":  return render_docx_preview(self.translated_path)
        if self.ext == ".xlsx":  return render_xlsx_preview(self.translated_path)
        return []

    # ---- Export ----
    def export_as(self, target_ext: str) -> Optional[str]:
        if not self.translated_path or not os.path.exists(self.translated_path):
            return None
        if target_ext == self.ext:
            return self.translated_path

        export_path = str(self.sdir / f"exported{target_ext}")
        try:
            if self.ext == ".docx" and target_ext == ".pdf":
                self._docx_to_pdf(self.translated_path, export_path)
            elif self.ext == ".pdf" and target_ext == ".docx":
                self._pdf_to_docx(self.translated_path, export_path)
            elif target_ext == ".pdf":
                self._generic_to_pdf(self.translated_path, export_path)
            else:
                return self.translated_path
            return export_path
        except Exception as exc:
            logger.error("Export failed: %s", exc)
            return self.translated_path

    def _docx_to_pdf(self, docx_path, pdf_path):
        try:
            doc = fitz.open(docx_path); doc.save(pdf_path); doc.close()
        except Exception:
            doc = Document(docx_path)
            c = rl_canvas.Canvas(pdf_path, pagesize=letter)
            w, h = letter; y = h - 40
            for para in doc.paragraphs:
                if para.text.strip():
                    if y < 40: c.showPage(); y = h - 40
                    c.drawString(40, y, para.text[:100]); y -= 16
            c.save()

    def _pdf_to_docx(self, pdf_path, docx_path):
        doc = Document(); pdf = fitz.open(pdf_path)
        for page in pdf:
            for line in page.get_text().split("\n"):
                if line.strip(): doc.add_paragraph(line)
        doc.save(docx_path); pdf.close()

    def _generic_to_pdf(self, src_path, pdf_path):
        c = rl_canvas.Canvas(pdf_path, pagesize=letter)
        c.drawString(40, letter[1]-40, f"Converted from {Path(src_path).name}")
        c.save()
