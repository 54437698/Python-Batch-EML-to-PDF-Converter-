import base64
import csv
import datetime
import hashlib
import html
import io
import json
import logging
import os
import platform
import re
import shutil
import subprocess
import sys
import urllib.error
import urllib.request
import tempfile
import threading
import traceback
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

# Standard Library Email Modules
import email
from email import policy
from email.header import decode_header, make_header
from email.message import Message
from email.utils import parsedate_to_datetime

# Silence noisy pypdf parser warnings ("Ignoring wrong pointing object...")
logging.getLogger("pypdf").setLevel(logging.ERROR)

# PDF Generation and Manipulation Libraries
import pypdf
from pypdf import PdfReader, PdfWriter
import reportlab
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    HRFlowable,
    Image as RLImage,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# Optional Pillow Support (normalizes WebP, CMYK, RGBA, TIFF images for ReportLab)
try:
    from PIL import Image as PILImage

    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# Optional cryptography check (needed by pypdf for AES-encrypted PDFs)
try:
    import cryptography

    CRYPTO_AVAILABLE = True
except ImportError:
    CRYPTO_AVAILABLE = False

# Optional Local OCR Support (PyMuPDF/pdftoppm + Tesseract/pytesseract)
try:
    import fitz  # PyMuPDF

    FITZ_AVAILABLE = True
except ImportError:
    FITZ_AVAILABLE = False

try:
    import pytesseract

    PYTESSERACT_AVAILABLE = True
except ImportError:
    PYTESSERACT_AVAILABLE = False

TESSERACT_BIN = shutil.which("tesseract")
PDFTOPPM_BIN = shutil.which("pdftoppm")
OCR_AVAILABLE = bool(
    (TESSERACT_BIN or PYTESSERACT_AVAILABLE)
    and (FITZ_AVAILABLE or PDFTOPPM_BIN)
)

# Optional DOCX Support
try:
    import docx
    from docx import Document as DocxDocument
    from docx.shared import Inches, Pt, RGBColor
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

# GUI Framework (CustomTkinter with standard Tkinter fallback)
try:
    import customtkinter as ctk

    GUI_MODE = "customtkinter"
except ImportError:
    try:
        import tkinter as ctk
        from tkinter import ttk, filedialog, messagebox

        GUI_MODE = "tkinter"
    except Exception:
        ctk = None
        GUI_MODE = "headless"


# ==========================================
# XML / UNICODE SANITIZATION & FONT SETUP
# ==========================================
_INVALID_XML_RE = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f\ud800-\udfff\ufdd0-\ufdef\ufffe\uffff]"
)

# Strip only genuine raw MIME base64 blocks or data:image/...;base64 URIs
# (Does NOT touch normal URLs or regular text)
_DATA_URI_B64_RE = re.compile(
    r"data:[a-zA-Z0-9.+/-]+;base64,[A-Za-z0-9+/=\s]{80,}",
    re.IGNORECASE,
)
_MIME_B64_BLOCK_RE = re.compile(
    r"(?is)Content-Transfer-Encoding:\s*base64\s*\n(?:[A-Za-z0-9+/=]{40,}\s*\n?){3,}"
)
_RAW_B64_RUN_RE = re.compile(
    r"(?:^[A-Za-z0-9+/=]{64,}\s*$\n?){6,}",
    re.MULTILINE,
)


def sanitize_xml_text(text: Any) -> str:
    """Strip NULL bytes, illegal XML control characters, and broken surrogates."""
    if text is None:
        return ""
    s = str(text)
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = _INVALID_XML_RE.sub("", s)
    return s.encode("utf-8", errors="ignore").decode("utf-8", errors="ignore")


def strip_raw_mime_and_base64(text: str) -> str:
    """
    Remove raw base64 attachment/MIME streams that sometimes leak into
    bounced/forwarded email bodies without touching normal URLs or prose.
    """
    if not text:
        return ""

    def _repl_bytes(m: re.Match) -> str:
        kb = len(m.group(0)) / 1024.0
        return f"\n[Embedded raw MIME/base64 stream stripped — {kb:.1f} KB]\n"

    text = _DATA_URI_B64_RE.sub("[Inline base64 data URI stripped]", text)
    text = _MIME_B64_BLOCK_RE.sub(_repl_bytes, text)
    text = _RAW_B64_RUN_RE.sub(_repl_bytes, text)
    return text


def register_unicode_fonts() -> Tuple[str, str, str]:
    """Register a Unicode TrueType font (Regular & Bold) across macOS, Windows, and Linux."""
    candidates = [
        (
            "/System/Library/Fonts/Supplemental/Arial.ttf",
            "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
            "Arial (macOS)",
        ),
        (
            "/Library/Fonts/Arial.ttf",
            "/Library/Fonts/Arial Bold.ttf",
            "Arial (macOS Library)",
        ),
        (
            "C:/Windows/Fonts/arial.ttf",
            "C:/Windows/Fonts/arialbd.ttf",
            "Arial (Windows)",
        ),
        (
            "C:/Windows/Fonts/segoeui.ttf",
            "C:/Windows/Fonts/segoeuib.ttf",
            "Segoe UI (Windows)",
        ),
        (
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            "Liberation Sans (Linux)",
        ),
        (
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "DejaVu Sans (Linux)",
        ),
    ]
    for reg_path, bold_path, label in candidates:
        if os.path.isfile(reg_path):
            try:
                pdfmetrics.registerFont(TTFont("UnicodeSans", reg_path))
                if os.path.isfile(bold_path):
                    pdfmetrics.registerFont(TTFont("UnicodeSans-Bold", bold_path))
                    return "UnicodeSans", "UnicodeSans-Bold", label
                return "UnicodeSans", "UnicodeSans", label
            except Exception:
                continue
    return "Helvetica", "Helvetica-Bold", "Helvetica (Fallback)"


FONT_REGULAR, FONT_BOLD, FONT_LABEL = register_unicode_fonts()


# ==========================================
# SLOTTED DATA MODELS (MEMORY-EFFICIENT)
# ==========================================
@dataclass(slots=True)
class AttachmentRecord:
    filename: str
    mime_type: str
    disposition: Optional[str]
    content_id: Optional[str]
    size_bytes: int
    sha256: str
    raw_bytes: bytes
    timestamp: datetime.datetime
    source_eml: str
    omitted_sig: bool = False
    saved_path: Optional[Path] = None
    saved_name: Optional[str] = None


@dataclass(slots=True)
class EmailRecord:
    path: Path
    subject: str
    sender: str
    to: str
    cc: str
    bcc: str
    date: datetime.datetime
    date_source: str
    body: str
    is_html: bool
    parse_warnings: List[str] = field(default_factory=list)
    attachments: List[AttachmentRecord] = field(default_factory=list)


# ==========================================
# DIAGNOSTICS & BUG REPORTING ENGINE
# ==========================================
class DiagnosticLogger:
    """Captures runtime logs, system telemetry, and stack traces for bug reporting."""

    def __init__(self) -> None:
        self.logs: List[str] = []
        self.last_error_trace: Optional[str] = None
        self.active_file: Optional[str] = None

    def log(self, message: str) -> str:
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        entry = f"[{timestamp}] {message}"
        self.logs.append(entry)
        return entry

    def record_error(self, err: Exception, context: str = "") -> str:
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        stack = traceback.format_exc()
        self.last_error_trace = (
            f"--- ERROR RECORDED AT {timestamp} ---\n"
            f"Context: {context}\n"
            f"Active File: {self.active_file or 'None'}\n"
            f"Exception Type: {type(err).__name__}\n"
            f"Message: {str(err)}\n"
            f"Stack Trace:\n{stack}\n"
        )
        self.logs.append(f"[{timestamp}] ❌ ERROR in {context}: {str(err)}")
        return self.last_error_trace

    def build_bug_report(self) -> str:
        ctk_version = getattr(ctk, "__version__", "Standard Tkinter / Headless")
        report = [
            "==================================================",
            "        EML ARCHIVAL STUDIO - BUG REPORT          ",
            "==================================================",
            f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            "",
            "--- SYSTEM & ENVIRONMENT ---",
            f"OS: {platform.system()} {platform.release()}",
            f"Architecture: {platform.machine()}",
            f"Python Version: {platform.python_version()} ({sys.executable})",
            "",
            "--- LIBRARY VERSIONS ---",
            f"ReportLab: {getattr(reportlab, '__version__', 'Unknown')}",
            f"Unicode Font: {FONT_LABEL}",
            f"PyPDF: {getattr(pypdf, '__version__', 'Unknown')} (AES cryptography installed: {CRYPTO_AVAILABLE})",
            f"Pillow: {PIL_AVAILABLE}",
            f"python-docx: {getattr(docx, '__version__', 'Not installed') if DOCX_AVAILABLE else 'Not installed'}",
            f"GUI Engine: {GUI_MODE} (Version: {ctk_version})",
            "",
            "--- ACTIVE CONTEXT ---",
            f"Processing File: {self.active_file or 'None'}",
            "",
            "--- RECENT EXECUTION LOGS ---",
        ]
        report.extend(self.logs[-60:] if self.logs else ["No execution logs recorded."])
        report.extend(
            [
                "",
                "--- LATEST CRASH / EXCEPTION TRACE ---",
                self.last_error_trace or "No critical exception recorded.",
            ]
        )
        return "\n".join(report)


diagnostics = DiagnosticLogger()


# ==========================================
# FORENSIC HELPERS (SIGNATURES, PDFs, IMAGES)
# ==========================================
_SIG_NAME_RE = re.compile(
    r"^(image\d+|img\d+|logo|icon|badge|banner|footer|header|spacer|pixel|tracking|social|facebook|twitter|linkedin|instagram|youtube)",
    re.IGNORECASE,
)


def is_pdf_attachment(att: AttachmentRecord) -> bool:
    """Detect PDFs reliably even if tagged as application/octet-stream."""
    mime = att.mime_type.lower()
    fname = att.filename.lower()
    return mime == "application/pdf" or fname.endswith(".pdf") or att.raw_bytes[:5] == b"%PDF-"


def is_image_attachment(att: AttachmentRecord) -> bool:
    mime = att.mime_type.lower()
    fname = att.filename.lower()
    return mime.startswith("image/") or fname.endswith(
        (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff")
    )


def is_inline_signature_image(att: AttachmentRecord) -> bool:
    """
    Only flag INLINE (cid: or Content-Disposition: inline) images that look like
    email signature logos/badges or tiny tracking graphics (<= 50 KB).
    Never skips standalone attachments.
    """
    if not is_image_attachment(att):
        return False
    is_inline = bool(att.content_id) or (att.disposition or "").lower() == "inline"
    if not is_inline:
        return False
    if att.size_bytes <= 50 * 1024:
        return True
    if _SIG_NAME_RE.search(att.filename) or "logo" in att.filename.lower() or "retina" in att.filename.lower():
        return True
    return False


def format_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def open_pdf_for_reading(pdf_bytes: bytes) -> Tuple[Optional[PdfReader], Optional[str]]:
    """
    Attempt to open a PDF safely.
    Returns (reader, None) on success or (None, reason_string) if locked/unreadable.
    """
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes), strict=False)
        if reader.is_encrypted:
            try:
                res = reader.decrypt("")
                if res == 0:
                    return None, "Password-protected / encrypted (no key available)"
            except Exception as ex:
                msg = str(ex)
                if "cryptography" in msg.lower():
                    return None, "AES-encrypted PDF (install 'cryptography>=3.1' to unlock)"
                return None, f"Encrypted PDF ({type(ex).__name__}: {msg})"
        _ = len(reader.pages)
        return reader, None
    except Exception as ex:
        msg = str(ex)
        if "cryptography" in msg.lower():
            return None, "AES-encrypted PDF (install 'cryptography>=3.1' to unlock)"
        return None, f"Unreadable PDF ({type(ex).__name__}: {msg})"


def ocr_pdf_pages(pdf_bytes: bytes, page_indices: List[int]) -> Dict[int, str]:
    """Run local Tesseract OCR on specific 0-based PDF page indices."""
    results: Dict[int, str] = {}
    if not OCR_AVAILABLE or not page_indices:
        return results

    with tempfile.TemporaryDirectory() as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        if FITZ_AVAILABLE:
            doc = fitz.open(stream=pdf_bytes, filetype="pdf")
            try:
                for p_idx in page_indices:
                    if 0 <= p_idx < len(doc):
                        pix = doc[p_idx].get_pixmap(dpi=200)
                        img_path = tmp_dir / f"page_{p_idx}.png"
                        pix.save(str(img_path))
                        results[p_idx] = _run_tesseract_on_image(img_path)
            finally:
                doc.close()
        elif PDFTOPPM_BIN:
            pdf_file = tmp_dir / "input.pdf"
            pdf_file.write_bytes(pdf_bytes)
            for p_idx in page_indices:
                p_num = p_idx + 1
                prefix = tmp_dir / f"page_{p_idx}"
                subprocess.run(
                    [PDFTOPPM_BIN, "-png", "-r", "200", "-f", str(p_num), "-l", str(p_num), str(pdf_file), str(prefix)],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    check=False,
                )
                pngs = sorted(tmp_dir.glob(f"page_{p_idx}*.png"))
                if pngs:
                    results[p_idx] = _run_tesseract_on_image(pngs[0])
    return results


def _run_tesseract_on_image(img_path: Path) -> str:
    if PYTESSERACT_AVAILABLE and PIL_AVAILABLE:
        try:
            with PILImage.open(img_path) as im:
                return sanitize_xml_text(pytesseract.image_to_string(im))
        except Exception:
            pass
    if TESSERACT_BIN:
        try:
            proc = subprocess.run(
                [TESSERACT_BIN, str(img_path), "stdout", "--psm", "3"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                check=False,
            )
            return sanitize_xml_text(proc.stdout or "")
        except Exception:
            pass
    return ""


def extract_pdf_pages_text(
    pdf_bytes: bytes,
    use_ocr: bool = False,
    ocr_cache: Optional[Dict[str, List[str]]] = None,
    sha256: Optional[str] = None,
) -> Tuple[List[str], Optional[str]]:
    """Extract clean UTF-8 text per page from a PDF attachment, with optional local OCR."""
    if use_ocr and sha256 and ocr_cache is not None and sha256 in ocr_cache:
        return ocr_cache[sha256], None

    reader, err = open_pdf_for_reading(pdf_bytes)
    if reader is None:
        return [], err
    pages_text: List[str] = []
    blank_indices: List[int] = []
    for idx, page in enumerate(reader.pages):
        try:
            txt = page.extract_text() or ""
        except Exception:
            txt = ""
        clean = sanitize_xml_text(txt)
        pages_text.append(clean)
        if use_ocr and len(clean.strip()) < 20:
            blank_indices.append(idx)

    if use_ocr and OCR_AVAILABLE and blank_indices:
        ocr_map = ocr_pdf_pages(pdf_bytes, blank_indices)
        for idx, ocr_txt in ocr_map.items():
            if ocr_txt.strip():
                pages_text[idx] = f"[OCR Extracted]\n{ocr_txt.strip()}"

    if use_ocr and sha256 and ocr_cache is not None:
        ocr_cache[sha256] = pages_text
    return pages_text, None


# ==========================================
# ROBUST DATE & HEADER DECODING
# ==========================================
_FILENAME_DT_RE = re.compile(r"(\d{4})[-_](\d{2})[-_](\d{2})(?:[T _-](\d{2})[:]?(\d{2})(?:[:]?(\d{2}))?)?")
_RECEIVED_DATE_RE = re.compile(r";\s*(.+)$")
_COMMON_DT_FORMATS = (
    "%Y-%m-%d %H:%M:%S%z",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%dT%H:%M:%S%z",
    "%Y-%m-%dT%H:%M:%S",
    "%d %b %Y %H:%M:%S %z",
    "%d/%m/%Y %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
)


def _try_parse_date_string(raw_str: str) -> Optional[datetime.datetime]:
    if not raw_str or not raw_str.strip():
        return None
    s = raw_str.strip()
    try:
        dt = parsedate_to_datetime(s)
        if dt is not None:
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=datetime.timezone.utc)
            return dt.astimezone(datetime.timezone.utc)
    except Exception:
        pass
    for fmt in _COMMON_DT_FORMATS:
        try:
            dt = datetime.datetime.strptime(s, fmt)
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=datetime.timezone.utc)
            return dt.astimezone(datetime.timezone.utc)
        except Exception:
            continue
    return None


def safe_decode_header(msg: Message, name: str, default: str = "") -> str:
    """Safely read a header even if policy.default raises on malformed tokens."""
    try:
        val = msg.get(name)
        if val is not None:
            return sanitize_xml_text(str(val))
        return default
    except Exception:
        # Fallback: read raw header from compat32-style raw_items or decode_header
        try:
            for k, v in msg.raw_items():
                if k.lower() == name.lower():
                    decoded = str(make_header(decode_header(v)))
                    return sanitize_xml_text(decoded)
        except Exception:
            pass
    return default


# ==========================================
# EML EXTRACTION & COMPACT RENDERING ENGINE
# ==========================================
class EMLProcessor:
    """Parses EML files with multi-tier fallbacks and renders compact PDFs."""

    def __init__(self, output_dir: Path, save_attachments: bool = True) -> None:
        self.output_dir = output_dir
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.save_attachments = save_attachments
        self.attachments_dir = self.output_dir / "attachments"
        if self.save_attachments:
            self.attachments_dir.mkdir(parents=True, exist_ok=True)

    def resolve_email_date(self, msg: Message, eml_path: Path) -> Tuple[datetime.datetime, str]:
        """
        Multi-tier date resolution:
        1. Date header (policy.default .datetime, then parsedate_to_datetime / strptime)
        2. Resent-Date / Delivery-Date headers
        3. Received headers (most recent hop timestamp)
        4. Timestamp in .eml filename (e.g. '2026-08-21 1354.eml')
        5. File modification time (mtime)
        """
        # Tier 1: Date header
        try:
            date_hdr = msg.get("Date")
            if date_hdr is not None:
                dt = getattr(date_hdr, "datetime", None)
                if dt is not None:
                    if dt.tzinfo is None:
                        dt = dt.replace(tzinfo=datetime.timezone.utc)
                    return dt.astimezone(datetime.timezone.utc), "Date header"
                dt2 = _try_parse_date_string(str(date_hdr))
                if dt2 is not None:
                    return dt2, "Date header (parsed)"
        except Exception:
            raw_d = safe_decode_header(msg, "Date")
            dt2 = _try_parse_date_string(raw_d)
            if dt2 is not None:
                return dt2, "Date header (fallback)"

        # Tier 2: Resent-Date / Delivery-Date
        for hdr_name in ("Resent-Date", "Delivery-Date"):
            raw_v = safe_decode_header(msg, hdr_name)
            dt2 = _try_parse_date_string(raw_v)
            if dt2 is not None:
                return dt2, f"{hdr_name} header"

        # Tier 3: Received headers
        try:
            for rec in msg.get_all("Received", []) or []:
                m = _RECEIVED_DATE_RE.search(str(rec))
                if m:
                    dt2 = _try_parse_date_string(m.group(1))
                    if dt2 is not None:
                        return dt2, "Received header"
        except Exception:
            pass

        # Tier 4: Filename timestamp
        m_fn = _FILENAME_DT_RE.search(eml_path.stem)
        if m_fn:
            try:
                y, mo, d = int(m_fn.group(1)), int(m_fn.group(2)), int(m_fn.group(3))
                hh = int(m_fn.group(4) or 0)
                mm_i = int(m_fn.group(5) or 0)
                ss = int(m_fn.group(6) or 0)
                return datetime.datetime(y, mo, d, hh, mm_i, ss, tzinfo=datetime.timezone.utc), "Filename"
            except Exception:
                pass

        # Tier 5: File mtime
        mtime = eml_path.stat().st_mtime
        return datetime.datetime.fromtimestamp(mtime, tz=datetime.timezone.utc), "File mtime"

    def _decode_text_part(self, part: Message) -> str:
        """Decode a text/* part safely, falling back through UTF-8 and Latin-1."""
        try:
            if hasattr(part, "get_content"):
                val = part.get_content()
                if isinstance(val, str):
                    return sanitize_xml_text(val)
        except Exception:
            pass
        raw_bytes = part.get_payload(decode=True)
        if raw_bytes is None:
            payload = part.get_payload()
            return sanitize_xml_text(payload if isinstance(payload, str) else "")
        charset = part.get_content_charset() or "utf-8"
        for enc in (charset, "utf-8", "latin-1"):
            try:
                return sanitize_xml_text(raw_bytes.decode(enc, errors="replace"))
            except LookupError:
                continue
        return sanitize_xml_text(raw_bytes.decode("utf-8", errors="replace"))

    def extract_eml_data(self, eml_path: Path) -> EmailRecord:
        diagnostics.active_file = eml_path.name
        warnings: List[str] = []

        with open(eml_path, "rb") as fp:
            raw_eml_bytes = fp.read()

        # Parse with modern policy.default; fall back to compat32 if parser itself fails
        try:
            msg: Message = email.message_from_bytes(raw_eml_bytes, policy=policy.default)
        except Exception as ex:
            warnings.append(f"Used compat32 fallback parser ({type(ex).__name__}: {ex})")
            msg = email.message_from_bytes(raw_eml_bytes, policy=policy.compat32)

        sent_date, date_source = self.resolve_email_date(msg, eml_path)
        if date_source != "Date header":
            warnings.append(f"Date resolved via {date_source}")

        subject = safe_decode_header(msg, "Subject", "No Subject") or "No Subject"
        sender = safe_decode_header(msg, "From", "Unknown Sender") or "Unknown Sender"
        to_recipients = safe_decode_header(msg, "To", "Unknown Recipient") or "Unknown Recipient"
        cc_recipients = safe_decode_header(msg, "Cc", "")
        bcc_recipients = safe_decode_header(msg, "Bcc", "")

        # Extract primary body (with compat32-safe fallback if get_body isn't present)
        body_text = ""
        is_html = False
        body_part: Optional[Message] = None

        if hasattr(msg, "get_body"):
            try:
                body_part = msg.get_body(preferencelist=("plain", "html"))
                if body_part and body_part.get_content_subtype() == "plain":
                    if not self._decode_text_part(body_part).strip():
                        html_cand = msg.get_body(preferencelist=("html",))
                        if html_cand:
                            body_part = html_cand
            except Exception:
                body_part = None

        if body_part is not None:
            is_html = body_part.get_content_subtype() == "html"
            body_text = self._decode_text_part(body_part)
        else:
            # Manual walk fallback for compat32 or malformed multipart trees
            plain_chunks: List[str] = []
            html_chunks: List[str] = []
            for part in msg.walk():
                if part.is_multipart():
                    continue
                disp = (part.get_content_disposition() or "").lower()
                if disp == "attachment":
                    continue
                ctype = part.get_content_type()
                if ctype == "text/plain":
                    plain_chunks.append(self._decode_text_part(part))
                elif ctype == "text/html":
                    html_chunks.append(self._decode_text_part(part))
            if "".join(plain_chunks).strip():
                body_text = "\n".join(plain_chunks)
                is_html = False
            elif html_chunks:
                body_text = "\n".join(html_chunks)
                is_html = True

        # Also extract text from forwarded message/rfc822 sub-messages if present
        rfc822_bodies: List[str] = []
        for part in msg.walk():
            if part.get_content_type() == "message/rfc822":
                sub_payload = part.get_payload()
                sub_msgs = sub_payload if isinstance(sub_payload, list) else [sub_payload]
                for sub in sub_msgs:
                    if isinstance(sub, Message):
                        sub_subj = safe_decode_header(sub, "Subject", "(No Subject)")
                        sub_from = safe_decode_header(sub, "From", "")
                        sub_date = safe_decode_header(sub, "Date", "")
                        sub_txt = ""
                        if hasattr(sub, "get_body"):
                            sb = sub.get_body(preferencelist=("plain", "html"))
                            if sb:
                                sub_txt = self.html_to_clean_text(
                                    self._decode_text_part(sb),
                                    sb.get_content_subtype() == "html",
                                )
                        if sub_txt:
                            rfc822_bodies.append(
                                f"--- Forwarded Message: {sub_subj} | From: {sub_from} | Date: {sub_date} ---\n{sub_txt}"
                            )

        if rfc822_bodies:
            extra = "\n\n".join(rfc822_bodies)
            body_text = f"{body_text}\n\n{extra}" if body_text.strip() else extra

        # Collect attachments (including inline images so CID logos get SHA-256 receipts)
        extracted_attachments: List[AttachmentRecord] = []
        seen_parts = set()

        for part in msg.walk():
            if part.is_multipart():
                continue
            if id(part) in seen_parts:
                continue
            if body_part is not None and part is body_part:
                continue

            disp = (part.get_content_disposition() or "").lower()
            cid = part.get("Content-ID")
            fname = part.get_filename()
            maintype = part.get_content_maintype()
            subtype = part.get_content_subtype()

            # Skip primary text/plain and text/html parts (already rendered as body)
            if disp != "attachment" and maintype == "text" and subtype in ("plain", "html") and not fname:
                continue

            if disp in ("attachment", "inline") or fname or cid or maintype in ("application", "image", "audio", "video"):
                raw_bytes = part.get_payload(decode=True)
                if not raw_bytes:
                    continue
                seen_parts.add(id(part))
                if not fname:
                    ext = subtype if subtype and subtype != "octet-stream" else "bin"
                    fname = f"attachment_{len(extracted_attachments) + 1}.{ext}"
                sha256 = hashlib.sha256(raw_bytes).hexdigest()
                extracted_attachments.append(
                    AttachmentRecord(
                        filename=sanitize_xml_text(fname),
                        mime_type=part.get_content_type(),
                        disposition=disp or None,
                        content_id=cid,
                        size_bytes=len(raw_bytes),
                        sha256=sha256,
                        raw_bytes=raw_bytes,
                        timestamp=sent_date,
                        source_eml=eml_path.name,
                    )
                )

        return EmailRecord(
            path=eml_path,
            subject=subject,
            sender=sender,
            to=to_recipients,
            cc=cc_recipients,
            bcc=bcc_recipients,
            date=sent_date,
            date_source=date_source,
            body=body_text,
            is_html=is_html,
            parse_warnings=warnings,
            attachments=extracted_attachments,
        )

    def html_to_clean_text(self, raw_body: str, is_html: bool) -> str:
        text = strip_raw_mime_and_base64(raw_body)
        if is_html:
            text = re.sub(r"(?is)<(script|style|head).*?>.*?(</\1>)", "", text)
            text = re.sub(r"(?i)<br\s*/?>", "\n", text)
            text = re.sub(r"(?i)</(p|div|tr|li|h[1-6]|blockquote)>", "\n", text)
            text = re.sub(r"(?i)<li[^>]*>", "• ", text)
            text = re.sub(r"<[^>]+>", "", text)
            text = html.unescape(text)
            text = strip_raw_mime_and_base64(text)

        lines = [line.rstrip() for line in text.splitlines()]
        compact = "\n".join(lines)
        compact = re.sub(r"\n{3,}", "\n\n", compact)
        return sanitize_xml_text(compact.strip())

    def generate_email_pdf(
        self,
        email_data: EmailRecord,
        output_pdf_path: Path,
        email_num: int,
        audit_notes: Optional[List[str]] = None,
    ) -> None:
        """Render a compact, space-efficient PDF for a single email."""
        diagnostics.active_file = f"{email_data.path.name} -> PDF"
        doc = SimpleDocTemplate(
            str(output_pdf_path),
            pagesize=A4,
            leftMargin=12 * mm,
            rightMargin=12 * mm,
            topMargin=11 * mm,
            bottomMargin=16 * mm,
        )

        banner_style = ParagraphStyle(
            "CompactBanner",
            fontName=FONT_BOLD,
            fontSize=10,
            leading=12,
            textColor=colors.HexColor("#0F172A"),
        )
        label_style = ParagraphStyle(
            "CompactLabel",
            fontName=FONT_BOLD,
            fontSize=8,
            leading=10,
            textColor=colors.HexColor("#475569"),
        )
        val_style = ParagraphStyle(
            "CompactVal",
            fontName=FONT_REGULAR,
            fontSize=8.5,
            leading=10.5,
            textColor=colors.HexColor("#1E293B"),
        )
        body_style = ParagraphStyle(
            "CompactBody",
            fontName=FONT_REGULAR,
            fontSize=9,
            leading=11.5,
            spaceAfter=3,
            textColor=colors.HexColor("#0F172A"),
        )
        audit_style = ParagraphStyle(
            "CompactAudit",
            fontName=FONT_REGULAR,
            fontSize=7.5,
            leading=9.5,
            spaceAfter=2,
            textColor=colors.HexColor("#64748B"),
        )

        date_str = email_data.date.strftime("%Y-%m-%d %H:%M:%S UTC")
        story: List[Any] = [
            Paragraph(f"Email #{email_num:03d}  |  {html.escape(date_str)}", banner_style),
            Spacer(1, 3),
        ]

        # Clamp massive header fields so a 200-recipient To: header never overflows a single Table row
        def _clamp(s: str, limit: int = 1200) -> str:
            return s if len(s) <= limit else s[:limit] + f"... [+{len(s) - limit} chars]"

        date_display = date_str if email_data.date_source == "Date header" else f"{date_str} ({email_data.date_source})"
        table_rows = [
            [Paragraph("Date (UTC):", label_style), Paragraph(html.escape(date_display), val_style)],
            [Paragraph("Subject:", label_style), Paragraph(html.escape(_clamp(email_data.subject, 600)), val_style)],
            [Paragraph("From:", label_style), Paragraph(html.escape(_clamp(email_data.sender, 600)), val_style)],
            [Paragraph("To:", label_style), Paragraph(html.escape(_clamp(email_data.to, 1000)), val_style)],
        ]
        if email_data.cc:
            table_rows.append([Paragraph("CC:", label_style), Paragraph(html.escape(_clamp(email_data.cc, 1000)), val_style)])
        if email_data.bcc:
            table_rows.append([Paragraph("BCC:", label_style), Paragraph(html.escape(_clamp(email_data.bcc, 800)), val_style)])

        visible_atts = [a for a in email_data.attachments if not a.omitted_sig]
        if visible_atts:
            att_summary = ", ".join(f"{a.filename} ({format_size(a.size_bytes)})" for a in visible_atts)
            table_rows.append([Paragraph("Attachments:", label_style), Paragraph(html.escape(_clamp(att_summary, 1200)), val_style)])

        header_table = Table(table_rows, colWidths=[23 * mm, 163 * mm])
        header_table.setStyle(
            TableStyle(
                [
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8FAFC")),
                    ("TOPPADDING", (0, 0), (-1, -1), 1.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )
        story.append(header_table)
        story.append(Spacer(1, 4))
        story.append(HRFlowable(width="100%", thickness=0.6, color=colors.HexColor("#CBD5E1")))
        story.append(Spacer(1, 5))

        clean_body = self.html_to_clean_text(email_data.body, email_data.is_html)
        if clean_body:
            paragraphs = clean_body.split("\n\n")
            for para in paragraphs:
                lines_html = "<br/>".join(html.escape(ln) for ln in para.splitlines() if ln.strip())
                if lines_html:
                    story.append(Paragraph(lines_html, body_style))
        else:
            story.append(Paragraph("<i>(No text body)</i>", audit_style))

        combined_notes = list(email_data.parse_warnings) + (audit_notes or [])
        if combined_notes:
            story.append(Spacer(1, 4))
            story.append(HRFlowable(width="100%", thickness=0.4, color=colors.HexColor("#E2E8F0")))
            story.append(Spacer(1, 2))
            for note in combined_notes:
                story.append(Paragraph(html.escape(sanitize_xml_text(note)), audit_style))

        doc.build(story)

    def generate_image_attachment_pdf(
        self, att: AttachmentRecord, output_pdf_path: Path
    ) -> Tuple[bool, Optional[str]]:
        """Render a standalone image attachment onto an exhibit page (normalizing formats via Pillow if present)."""
        try:
            img_bytes = att.raw_bytes
            if PIL_AVAILABLE:
                with PILImage.open(io.BytesIO(img_bytes)) as pil_im:
                    if pil_im.mode not in ("RGB", "L"):
                        pil_im = pil_im.convert("RGB")
                    buf = io.BytesIO()
                    pil_im.save(buf, format="PNG")
                    img_bytes = buf.getvalue()

            doc = SimpleDocTemplate(
                str(output_pdf_path),
                pagesize=A4,
                leftMargin=12 * mm,
                rightMargin=12 * mm,
                topMargin=12 * mm,
                bottomMargin=16 * mm,
            )
            title_style = ParagraphStyle(
                "ImgExhibitTitle",
                fontName=FONT_BOLD,
                fontSize=9,
                leading=11,
                textColor=colors.HexColor("#1E293B"),
            )
            rl_img = RLImage(io.BytesIO(img_bytes))
            max_w = 186 * mm
            max_h = 245 * mm
            iw, ih = rl_img.drawWidth, rl_img.drawHeight
            if iw > 0 and ih > 0:
                scale = min(max_w / iw, max_h / ih, 1.0)
                rl_img.drawWidth = iw * scale
                rl_img.drawHeight = ih * scale
            story = [
                Paragraph(
                    f"EXHIBIT ATTACHMENT: {html.escape(att.filename)} ({format_size(att.size_bytes)})",
                    title_style,
                ),
                Spacer(1, 5),
                rl_img,
            ]
            doc.build(story)
            return True, None
        except Exception as ex:
            return False, f"{type(ex).__name__}: {ex}"

    def stamp_master_page_numbers(
        self,
        raw_pdf_path: Path,
        final_pdf_path: Path,
        bookmarks: List[Tuple[str, int, List[Tuple[str, int]]]],
        progress_cb: Optional[Callable[[int, int], None]] = None,
    ) -> int:
        """Stamp continuous 'Page X of Y' footers using PdfWriter(clone_from=...) and add bookmarks."""
        reader = PdfReader(str(raw_pdf_path), strict=False)
        total_pages = len(reader.pages)

        overlay_buf = io.BytesIO()
        c = canvas.Canvas(overlay_buf, pagesize=A4)
        for idx, page in enumerate(reader.pages, start=1):
            w = float(page.mediabox.width)
            h = float(page.mediabox.height)
            c.setPageSize((w, h))
            c.saveState()
            c.setFont(FONT_REGULAR, 7.5)
            c.setFillColor(colors.HexColor("#64748B"))
            c.drawRightString(w - 12 * mm, 7 * mm, f"Page {idx} of {total_pages}")
            c.restoreState()
            c.showPage()
        c.save()
        overlay_buf.seek(0)
        overlay_reader = PdfReader(overlay_buf)

        writer = PdfWriter(clone_from=reader)
        for idx, page in enumerate(writer.pages):
            page.merge_page(overlay_reader.pages[idx])
            if progress_cb and ((idx + 1) % 100 == 0 or (idx + 1) == total_pages):
                progress_cb(idx + 1, total_pages)

        for email_title, email_page_idx, child_bookmarks in bookmarks:
            if 0 <= email_page_idx < total_pages:
                parent_bm = writer.add_outline_item(email_title, email_page_idx)
                for child_title, child_page_idx in child_bookmarks:
                    if 0 <= child_page_idx < total_pages:
                        writer.add_outline_item(child_title, child_page_idx, parent=parent_bm)

        with open(final_pdf_path, "wb") as fout:
            writer.write(fout)

        return total_pages


# ==========================================
# COMPACT DOCX & MARKDOWN EXPORTERS
# ==========================================
def _set_cell_shading(cell: Any, hex_color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def export_docx_volume(
    email_items: List[Tuple[int, EmailRecord]],
    processor: EMLProcessor,
    docx_path: Path,
    include_pdf_text: bool = True,
    dedup_pdfs: bool = False,
    use_ocr: bool = False,
    ocr_cache: Optional[Dict[str, List[str]]] = None,
    progress_cb: Optional[Callable[[int, int], None]] = None,
) -> Path:
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx is not installed. Run: pip install python-docx")

    doc = DocxDocument()
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.6)
        sec.right_margin = Inches(0.6)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Arial"
    normal_style.font.size = Pt(9)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(2)

    seen_pdf_hashes: Dict[str, Tuple[int, str]] = {}
    total = len(email_items)

    for pos, (global_idx, em) in enumerate(email_items, start=1):
        if pos > 1:
            doc.add_page_break()

        date_str = em.date.strftime("%Y-%m-%d %H:%M:%S UTC")
        h = doc.add_paragraph()
        h.paragraph_format.space_after = Pt(3)
        run_h = h.add_run(sanitize_xml_text(f"Email #{global_idx:03d} — {date_str}"))
        run_h.bold = True
        run_h.font.size = Pt(10.5)
        run_h.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

        rows_data = [
            ("Date (UTC):", date_str if em.date_source == "Date header" else f"{date_str} ({em.date_source})"),
            ("Subject:", em.subject),
            ("From:", em.sender),
            ("To:", em.to),
        ]
        if em.cc:
            rows_data.append(("CC:", em.cc))
        visible_atts = [a for a in em.attachments if not a.omitted_sig]
        if visible_atts:
            rows_data.append(
                (
                    "Attachments:",
                    ", ".join(f"{a.filename} ({format_size(a.size_bytes)})" for a in visible_atts),
                )
            )

        tbl = doc.add_table(rows=len(rows_data), cols=2)
        tbl.autofit = False
        for r_i, (lbl, val) in enumerate(rows_data):
            c0, c1 = tbl.rows[r_i].cells
            c0.width = Inches(1.0)
            c1.width = Inches(6.2)
            _set_cell_shading(c0, "F1F5F9")
            _set_cell_shading(c1, "F8FAFC")
            p0 = c0.paragraphs[0]
            p0.paragraph_format.space_after = Pt(1)
            r0 = p0.add_run(sanitize_xml_text(lbl))
            r0.bold = True
            r0.font.size = Pt(8)
            p1 = c1.paragraphs[0]
            p1.paragraph_format.space_after = Pt(1)
            r1 = p1.add_run(sanitize_xml_text(val))
            r1.font.size = Pt(8.5)

        body_text = processor.html_to_clean_text(em.body, em.is_html)
        if body_text:
            for para in body_text.split("\n\n"):
                p = doc.add_paragraph(sanitize_xml_text(para))
                p.paragraph_format.space_after = Pt(2.5)

        for att in em.attachments:
            if att.omitted_sig:
                p = doc.add_paragraph()
                r = p.add_run(
                    sanitize_xml_text(
                        f"[Inline signature image omitted: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {att.sha256[:16]}...]"
                    )
                )
                r.font.size = Pt(7.5)
                r.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
                continue

            if include_pdf_text and is_pdf_attachment(att):
                sha = att.sha256
                if dedup_pdfs and sha in seen_pdf_hashes:
                    first_idx, first_dt = seen_pdf_hashes[sha]
                    p = doc.add_paragraph()
                    r = p.add_run(
                        sanitize_xml_text(
                            f"[Duplicate PDF cross-referenced: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {sha[:16]}... | Already extracted at Email #{first_idx:03d} ({first_dt})]"
                        )
                    )
                    r.font.size = Pt(8)
                    r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
                    continue

                pages_txt, err = extract_pdf_pages_text(att.raw_bytes, use_ocr=use_ocr, ocr_cache=ocr_cache, sha256=sha)
                if err:
                    saved_rel = f"/attachments/{att.saved_name}" if att.saved_name else att.filename
                    p = doc.add_paragraph()
                    r = p.add_run(
                        sanitize_xml_text(
                            f"[Encrypted/unreadable PDF bypassed — {err}: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {sha[:16]}... | Saved intact in {saved_rel}]"
                        )
                    )
                    r.font.size = Pt(8)
                    r.font.color.rgb = RGBColor(0xB4, 0x53, 0x09)
                else:
                    seen_pdf_hashes[sha] = (global_idx, date_str)
                    ah = doc.add_paragraph()
                    ar = ah.add_run(sanitize_xml_text(f"EXHIBIT ATTACHMENT: {att.filename} ({len(pages_txt)} pages)"))
                    ar.bold = True
                    ar.font.size = Pt(9)
                    for p_num, p_txt in enumerate(pages_txt, start=1):
                        ph = doc.add_paragraph()
                        pr = ph.add_run(sanitize_xml_text(f"--- [Attachment Page {p_num}] ---"))
                        pr.font.size = Pt(7.5)
                        pr.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
                        if p_txt.strip():
                            doc.add_paragraph(sanitize_xml_text(p_txt))

        if progress_cb and (pos % 25 == 0 or pos == total):
            progress_cb(pos, total)

    doc.save(str(docx_path))
    return docx_path


def export_markdown_volume(
    email_items: List[Tuple[int, EmailRecord]],
    processor: EMLProcessor,
    md_path: Path,
    title: str = "Master Chronological Email Archive",
    include_pdf_text: bool = True,
    dedup_pdfs: bool = False,
    use_ocr: bool = False,
    ocr_cache: Optional[Dict[str, List[str]]] = None,
) -> Path:
    seen_pdf_hashes: Dict[str, Tuple[int, str]] = {}
    chunks: List[str] = [f"# {title}\n"]

    for global_idx, em in email_items:
        date_str = em.date.strftime("%Y-%m-%d %H:%M:%S UTC")
        chunks.append(f"\n---\n\n## Email #{global_idx:03d} — {date_str}\n")
        chunks.append(f"- **Date (UTC):** {date_str} ({em.date_source})")
        chunks.append(f"- **Subject:** {em.subject}")
        chunks.append(f"- **From:** {em.sender}")
        chunks.append(f"- **To:** {em.to}")
        if em.cc:
            chunks.append(f"- **CC:** {em.cc}")
        visible_atts = [a for a in em.attachments if not a.omitted_sig]
        if visible_atts:
            chunks.append(
                "- **Attachments:** "
                + ", ".join(f"{a.filename} ({format_size(a.size_bytes)})" for a in visible_atts)
            )
        chunks.append("")

        body_text = processor.html_to_clean_text(em.body, em.is_html)
        if body_text:
            chunks.append(body_text + "\n")

        for att in em.attachments:
            if att.omitted_sig:
                chunks.append(
                    f"> *[Inline signature image omitted: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {att.sha256[:16]}...]*"
                )
                continue
            if include_pdf_text and is_pdf_attachment(att):
                sha = att.sha256
                if dedup_pdfs and sha in seen_pdf_hashes:
                    first_idx, first_dt = seen_pdf_hashes[sha]
                    chunks.append(
                        f"> *[Duplicate PDF cross-referenced: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {sha[:16]}... | Already extracted at Email #{first_idx:03d} ({first_dt})]*"
                    )
                    continue
                pages_txt, err = extract_pdf_pages_text(att.raw_bytes, use_ocr=use_ocr, ocr_cache=ocr_cache, sha256=sha)
                if err:
                    saved_rel = f"/attachments/{att.saved_name}" if att.saved_name else att.filename
                    chunks.append(
                        f"> *[Encrypted/unreadable PDF bypassed — {err}: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {sha[:16]}... | Saved intact in {saved_rel}]*"
                    )
                else:
                    seen_pdf_hashes[sha] = (global_idx, date_str)
                    chunks.append(f"\n### EXHIBIT ATTACHMENT: {att.filename} ({len(pages_txt)} pages)\n")
                    for p_num, p_txt in enumerate(pages_txt, start=1):
                        chunks.append(f"#### [Attachment Page {p_num}]")
                        if p_txt.strip():
                            chunks.append(p_txt + "\n")

    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(chunks))
    return md_path


def compile_pdf_volume(
    email_items: List[Tuple[int, EmailRecord]],
    processor: EMLProcessor,
    pdf_path: Path,
    embed_atts: bool,
    embed_imgs: bool,
    dedup_pdfs: bool,
    log_cb: Callable[[str], None],
) -> Tuple[int, int, int]:
    master_writer = PdfWriter()
    bookmarks: List[Tuple[str, int, List[Tuple[str, int]]]] = []
    seen_pdfs: Dict[str, Tuple[int, str]] = {}
    dup_count = 0
    locked_count = 0

    with tempfile.TemporaryDirectory() as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        for pos, (global_idx, em) in enumerate(email_items, start=1):
            date_short = em.date.strftime("%Y-%m-%d %H:%M UTC")
            audit_notes: List[str] = []
            pdfs_to_append: List[Tuple[str, PdfReader, str]] = []
            imgs_to_append: List[Tuple[str, Path]] = []

            for att in em.attachments:
                if att.omitted_sig:
                    audit_notes.append(
                        f"[Inline signature image omitted: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {att.sha256[:16]}...]"
                    )
                    continue

                if embed_atts and is_pdf_attachment(att):
                    sha = att.sha256
                    if dedup_pdfs and sha in seen_pdfs:
                        first_page, first_dt = seen_pdfs[sha]
                        dup_count += 1
                        audit_notes.append(
                            f"[Duplicate PDF cross-referenced: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {sha[:16]}... | Included in full at Archive Page {first_page} ({first_dt})]"
                        )
                        continue

                    reader, err = open_pdf_for_reading(att.raw_bytes)
                    if reader is None:
                        locked_count += 1
                        saved_rel = f"/attachments/{att.saved_name}" if att.saved_name else att.filename
                        audit_notes.append(
                            f"[Encrypted/unreadable PDF bypassed — {err}: {att.filename} | {format_size(att.size_bytes)} | SHA-256: {sha[:16]}... | Saved intact in {saved_rel}]"
                        )
                        log_cb(f"🔒 Bypassed PDF ({err}): {att.filename}")
                    else:
                        pdfs_to_append.append((att.filename, reader, sha))
                elif embed_imgs and is_image_attachment(att):
                    img_pdf_path = tmp_dir / f"img_{global_idx}_{len(imgs_to_append)}.pdf"
                    ok, img_err = processor.generate_image_attachment_pdf(att, img_pdf_path)
                    if ok:
                        imgs_to_append.append((att.filename, img_pdf_path))
                    else:
                        saved_rel = f"/attachments/{att.saved_name}" if att.saved_name else att.filename
                        audit_notes.append(
                            f"[Image attachment could not render in PDF ({img_err}): {att.filename} | Saved intact in {saved_rel}]"
                        )
                        log_cb(f"⚠️ Image render failed ({img_err}): {att.filename}")

            email_pdf_path = tmp_dir / f"email_{global_idx:04d}.pdf"
            processor.generate_email_pdf(em, email_pdf_path, email_num=global_idx, audit_notes=audit_notes)

            email_start_page = len(master_writer.pages)
            email_reader = PdfReader(str(email_pdf_path))
            for p in email_reader.pages:
                master_writer.add_page(p)

            child_bms: List[Tuple[str, int]] = []
            for fname, att_reader, sha in pdfs_to_append:
                att_start_page = len(master_writer.pages)
                if sha not in seen_pdfs:
                    seen_pdfs[sha] = (att_start_page + 1, date_short)
                for p in att_reader.pages:
                    master_writer.add_page(p)
                child_bms.append((f"📎 {fname}", att_start_page))

            for fname, img_pdf_path in imgs_to_append:
                img_start_page = len(master_writer.pages)
                img_reader = PdfReader(str(img_pdf_path))
                for p in img_reader.pages:
                    master_writer.add_page(p)
                child_bms.append((f"🖼️ {fname}", img_start_page))

            bm_title = f"{global_idx:03d} | {em.date.strftime('%Y-%m-%d')} | {em.subject[:45]}"
            bookmarks.append((bm_title, email_start_page, child_bms))

            if pos % 25 == 0 or pos == len(email_items):
                log_cb(f"   [{pos}/{len(email_items)}] Compiled in {pdf_path.name}: {em.subject[:45]}")

        temp_master = tmp_dir / "temp_master_raw.pdf"
        with open(temp_master, "wb") as ftmp:
            master_writer.write(ftmp)

        total_pages = processor.stamp_master_page_numbers(
            temp_master,
            pdf_path,
            bookmarks,
            progress_cb=lambda cur, tot: log_cb(f"   Stamped {pdf_path.name}: page {cur}/{tot}..."),
        )
    return total_pages, dup_count, locked_count


# ==========================================
# CORE BATCH PIPELINE (GUI & HEADLESS)
# ==========================================
def discover_eml_files(in_path: Path, recursive: bool = True) -> List[Path]:
    """Find .eml/.EML files (recursively by default) so subfoldered mail is never missed."""
    iterator = in_path.rglob("*") if recursive else in_path.iterdir()
    files = [p for p in iterator if p.is_file() and p.suffix.lower() == ".eml"]
    return sorted(files)


def write_archive_manifest(
    out_path: Path,
    indexed_emails: List[Tuple[int, EmailRecord]],
    failed_files: List[Tuple[Path, str]],
) -> Path:
    """Write a complete 100%-accounted CSV manifest of every input .eml file."""
    manifest_path = out_path / "00_Archive_Manifest.csv"
    with open(manifest_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Email #", "Status", "Date (UTC)", "Date Source", "Subject", "From", "Attachments", "Warnings / Error", "Source File"])
        for idx, em in indexed_emails:
            att_count = sum(1 for a in em.attachments if not a.omitted_sig)
            w.writerow([
                f"{idx:03d}",
                "OK" if not em.parse_warnings else "OK (With Notes)",
                em.date.strftime("%Y-%m-%d %H:%M:%S UTC"),
                em.date_source,
                em.subject,
                em.sender,
                att_count,
                "; ".join(em.parse_warnings),
                str(em.path),
            ])
        for fpath, err in failed_files:
            w.writerow(["FAILED", "ERROR", "", "", "", "", 0, err, str(fpath)])
    return manifest_path


def _call_ai_endpoint(
    endpoint_url: str,
    model_name: str,
    prompt: str,
    api_key: str = "",
    timeout_sec: int = 120,
) -> str:
    '''Call local Ollama (/api/generate or /api/chat) or OpenAI-compatible (/v1/chat/completions).'''
    url_lower = endpoint_url.strip().lower()
    headers = {"Content-Type": "application/json"}
    if api_key.strip():
        headers["Authorization"] = f"Bearer {api_key.strip()}"

    if "/api/generate" in url_lower:
        payload = {"model": model_name, "prompt": prompt, "stream": False}
    elif "/api/chat" in url_lower:
        payload = {
            "model": model_name,
            "messages": [{"role": "user", "content": prompt}],
            "stream": False,
        }
    else:
        payload = {
            "model": model_name,
            "messages": [
                {
                    "role": "system",
                    "content": "You are a strict legal/archival indexing assistant. Summarize only facts explicitly present in the provided emails. Always cite Email #XXX.",
                },
                {"role": "user", "content": prompt},
            ],
            "temperature": 0.1,
        }

    req = urllib.request.Request(
        endpoint_url.strip(),
        data=json.dumps(payload).encode("utf-8"),
        headers=headers,
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
    data = json.loads(raw)

    if "response" in data:
        return str(data["response"]).strip()
    if "message" in data and isinstance(data["message"], dict):
        return str(data["message"].get("content", "")).strip()
    if "choices" in data and data["choices"]:
        choice = data["choices"][0]
        if isinstance(choice, dict):
            msg = choice.get("message") or {}
            return str(msg.get("content") or choice.get("text") or "").strip()
    raise RuntimeError(f"Unrecognized AI response format: {list(data.keys())}")


def run_ai_chronology_pass(
    indexed_emails: List[Tuple[int, EmailRecord]],
    processor: EMLProcessor,
    out_path: Path,
    endpoint_url: str,
    model_name: str,
    api_key: str,
    log_cb: Callable[[str], None],
    batch_size: int = 15,
) -> Path:
    '''
    Read-only AI post-processing pass on top of the deterministic archive.
    Never modifies the verbatim PDF/DOCX/MD or 00_Archive_Manifest.csv.
    '''
    ai_path = out_path / "00_AI_Chronology_and_Index.md"
    sections: List[str] = [
        "# AI Chronology & Case Index",
        "",
        f"> **Generated:** {datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%d %H:%M UTC')} | **Model:** `{model_name}` | **Endpoint:** `{endpoint_url}`",
        "> **Note:** This is an AI-generated index layered on top of the deterministic archive. Verify every point against the referenced `Email #XXX` records in `00_Master_Chronological_Archive` and `00_Archive_Manifest.csv`.",
        "",
    ]

    total = len(indexed_emails)
    for start in range(0, total, batch_size):
        chunk = indexed_emails[start : start + batch_size]
        first_num = chunk[0][0]
        last_num = chunk[-1][0]
        date_span = f"{chunk[0][1].date.strftime('%Y-%m-%d')} to {chunk[-1][1].date.strftime('%Y-%m-%d')}"

        email_blocks: List[str] = []
        for idx, em in chunk:
            clean_body = processor.html_to_clean_text(em.body, em.is_html)[:1400]
            atts = ", ".join(a.filename for a in em.attachments if not a.omitted_sig) or "None"
            email_blocks.append(
                f"=== Email #{idx:03d} | {em.date.strftime('%Y-%m-%d %H:%M UTC')} ===\n"
                f"From: {em.sender}\nTo: {em.to}\nSubject: {em.subject}\nAttachments: {atts}\n"
                f"Body Excerpt:\n{clean_body}\n"
            )

        prompt = (
            "Create a concise chronological bullet-point index of the following emails. "
            "For each significant email or event, include: Date, Email #XXX, Parties, Key Action/Order/Deadline, and Attachments. "
            "Do NOT invent any facts not in the text.\n\n"
            + "\n".join(email_blocks)
        )

        log_cb(f"🤖 AI indexing Emails #{first_num:03d}–#{last_num:03d} ({date_span})...")
        try:
            summary = _call_ai_endpoint(endpoint_url, model_name, prompt, api_key=api_key)
            sections.append(f"## Emails #{first_num:03d}–#{last_num:03d} ({date_span})\n")
            sections.append(summary + "\n")
        except Exception as ex:
            err_msg = f"{type(ex).__name__}: {ex}"
            log_cb(f"⚠️ AI batch #{first_num:03d}–#{last_num:03d} failed: {err_msg}")
            sections.append(f"## Emails #{first_num:03d}–#{last_num:03d} ({date_span})\n")
            sections.append(f"> *[AI call failed: {err_msg}]*\n")

    ai_path.write_text("\n".join(sections), encoding="utf-8")
    return ai_path


def run_eml_batch(
    in_dir: str,
    out_dir: str,
    opts: Dict[str, Any],
    log_cb: Callable[[str], None],
    prog_cb: Callable[[float], None],
) -> Dict[str, Any]:
    in_path = Path(in_dir)
    out_path = Path(out_dir)
    save_atts = opts.get("save_attachments", True)
    recursive = opts.get("recursive_scan", True)
    processor = EMLProcessor(out_path, save_attachments=save_atts)

    eml_files = discover_eml_files(in_path, recursive=recursive)
    total = len(eml_files)
    if total == 0:
        log_cb("⚠️ No .eml files located in the source directory.")
        return {"emails": 0, "failed": 0}

    log_cb(f"🔍 Discovered {total} .eml files ({'recursive' if recursive else 'top-level'}). Parsing...")

    parsed_emails: List[EmailRecord] = []
    failed_files: List[Tuple[Path, str]] = []

    for idx, eml in enumerate(eml_files, start=1):
        try:
            parsed_emails.append(processor.extract_eml_data(eml))
        except Exception as ex:
            err_msg = f"{type(ex).__name__}: {ex}"
            failed_files.append((eml, err_msg))
            diagnostics.record_error(ex, context=f"Parsing {eml.name}")
            log_cb(f"❌ FAILED to parse '{eml.name}': {err_msg}")
        if idx % 25 == 0 or idx == total:
            prog_cb((idx / total) * 0.25)

    if not parsed_emails:
        raise RuntimeError("Failed to parse any valid .eml files.")

    parsed_emails.sort(key=lambda x: x.date)
    earliest = parsed_emails[0].date.strftime("%Y-%m-%d")
    latest = parsed_emails[-1].date.strftime("%Y-%m-%d")
    log_cb(f"📅 Sorted {len(parsed_emails)}/{total} emails chronologically ({earliest} → {latest}).")
    if failed_files:
        log_cb(f"⚠️ {len(failed_files)} file(s) failed — listed in 00_Archive_Manifest.csv.")

    # Process & optionally save attachments to /attachments/
    skip_sigs = opts.get("skip_sigs", True)
    saved_count = 0
    sig_skipped = 0
    att_counter = 0

    for em in parsed_emails:
        for att in em.attachments:
            if skip_sigs and is_inline_signature_image(att):
                att.omitted_sig = True
                sig_skipped += 1
                continue
            att.omitted_sig = False
            if save_atts:
                att_counter += 1
                time_str = att.timestamp.strftime("%Y%m%d_%H%M%S")
                clean_name = re.sub(r'[\\/*?:"<>|]', "_", att.filename)
                saved_name = f"{att_counter:03d}_{time_str}_{clean_name}"
                target_file = processor.attachments_dir / saved_name
                with open(target_file, "wb") as f:
                    f.write(att.raw_bytes)
                att.saved_path = target_file
                att.saved_name = saved_name
                saved_count += 1

    if save_atts:
        log_cb(f"📎 Saved {saved_count} attachments to /attachments/ (omitted {sig_skipped} inline sig logos with SHA-256 receipts).")

    indexed_emails: List[Tuple[int, EmailRecord]] = list(enumerate(parsed_emails, start=1))
    manifest_path = write_archive_manifest(out_path, indexed_emails, failed_files)
    log_cb(f"📋 Manifest written: {manifest_path.name} ({len(indexed_emails)} OK, {len(failed_files)} failed)")

    split_monthly = opts.get("split_monthly", False)
    if split_monthly:
        grouped: Dict[str, List[Tuple[int, EmailRecord]]] = defaultdict(list)
        for global_idx, em in indexed_emails:
            grouped[em.date.strftime("%Y-%m")].append((global_idx, em))
        volumes = [
            (f"{vol_i:02d}_{ym}_Chronological_Archive", f"Chronological Email Archive — {ym}", items)
            for vol_i, (ym, items) in enumerate(sorted(grouped.items()), start=1)
        ]
    else:
        volumes = [
            ("00_Master_Chronological_Archive", "Master Chronological Email Archive", indexed_emails)
        ]

    results: Dict[str, Any] = {
        "emails": len(parsed_emails),
        "failed": len(failed_files),
        "sig_skipped": sig_skipped,
        "manifest": manifest_path,
        "pdf_files": [],
        "docx_files": [],
        "md_files": [],
    }
    num_vols = len(volumes)
    use_ocr = bool(opts.get("use_ocr", False))
    ocr_cache: Dict[str, List[str]] = {}
    if use_ocr:
        if OCR_AVAILABLE:
            log_cb("🔎 Local OCR enabled for scanned PDF pages (Tesseract).")
        else:
            log_cb("⚠️ Local OCR requested, but Tesseract + PyMuPDF/pdftoppm not found on this machine.")
            use_ocr = False

    # 1. PDF Compilation
    if opts.get("merge_pdf", True):
        dedup_pdfs = opts.get("dedup_pdfs", False)
        embed_atts = opts.get("embed_atts", True)
        embed_imgs = opts.get("embed_images", True)
        total_pages_all = 0

        for v_i, (stem, _, items) in enumerate(volumes, start=1):
            pdf_path = out_path / f"{stem}.pdf"
            pages, dup_c, lock_c = compile_pdf_volume(
                items, processor, pdf_path, embed_atts, embed_imgs, dedup_pdfs, log_cb
            )
            total_pages_all += pages
            results["pdf_files"].append(pdf_path)
            log_cb(
                f"🎉 PDF Volume compiled: {pdf_path.name} ({len(items)} emails, {pages} pages, "
                f"{dup_c} duplicate PDFs cross-referenced, {lock_c} locked PDFs noted)."
            )
            prog_cb(0.25 + (v_i / num_vols) * 0.50)

        results["pdf_pages"] = total_pages_all
        if len(results["pdf_files"]) == 1:
            results["master_pdf"] = results["pdf_files"][0]

    prog_cb(0.78)

    # 2. Compact DOCX Export
    if opts.get("export_docx", False):
        if not DOCX_AVAILABLE:
            log_cb("⚠️ Skipping DOCX export: python-docx not installed (run: pip install python-docx).")
        else:
            log_cb("📘 Building Compact DOCX archive...")
            for stem, _, items in volumes:
                docx_path = out_path / f"{stem}.docx"
                export_docx_volume(
                    items,
                    processor,
                    docx_path,
                    include_pdf_text=opts.get("include_pdf_text", True),
                    dedup_pdfs=opts.get("dedup_pdfs", False),
                    use_ocr=use_ocr,
                    ocr_cache=ocr_cache,
                    progress_cb=lambda cur, tot, s=stem: log_cb(f"   DOCX ({s}): {cur}/{tot} emails..."),
                )
                results["docx_files"].append(docx_path)
                log_cb(f"📘 Compact DOCX exported: {docx_path.name} ({format_size(docx_path.stat().st_size)})")
            if len(results["docx_files"]) == 1:
                results["master_docx"] = results["docx_files"][0]

    prog_cb(0.90)

    # 3. Lightweight Markdown Export
    if opts.get("export_md", False):
        log_cb("📝 Building Lightweight Markdown archive...")
        for stem, title, items in volumes:
            md_path = out_path / f"{stem}.md"
            export_markdown_volume(
                items,
                processor,
                md_path,
                title=title,
                include_pdf_text=opts.get("include_pdf_text", True),
                dedup_pdfs=opts.get("dedup_pdfs", False),
                use_ocr=use_ocr,
                ocr_cache=ocr_cache,
            )
            results["md_files"].append(md_path)
            log_cb(f"📝 Lightweight Markdown exported: {md_path.name} ({format_size(md_path.stat().st_size)})")
        if len(results["md_files"]) == 1:
            results["master_md"] = results["md_files"][0]

    # 4. Optional AI Chronology & Index Pass (Read-Only Overlay)
    if opts.get("run_ai_index", False):
        endpoint = str(opts.get("ai_endpoint", "http://localhost:11434/api/generate")).strip()
        model = str(opts.get("ai_model", "llama3.1")).strip()
        api_key = str(opts.get("ai_api_key", "")).strip()
        if endpoint and model:
            ai_path = run_ai_chronology_pass(
                indexed_emails, processor, out_path, endpoint, model, api_key, log_cb
            )
            results["ai_index"] = ai_path
            log_cb(f"🤖 AI Chronology written: {ai_path.name}")

    prog_cb(1.0)
    log_cb("✅ Batch processing completed!" if not failed_files else f"⚠️ Batch completed with {len(failed_files)} failed file(s) — see 00_Archive_Manifest.csv.")
    return results


# ==========================================
# MODERN GUI & BUG REPORTER WINDOW
# ==========================================
class BugReportWindow:
    def __init__(self, parent: Any) -> None:
        if GUI_MODE == "customtkinter":
            self.top = ctk.CTkToplevel(parent)
            self.top.title("Diagnostics & Bug Reporter")
            self.top.geometry("720x540")
            self.top.grab_set()

            ctk.CTkLabel(
                self.top,
                text="🛠️ System Diagnostics & Bug Reporter",
                font=ctk.CTkFont(size=18, weight="bold"),
            ).pack(anchor="w", padx=20, pady=(15, 5))

            self.text_box = ctk.CTkTextbox(self.top, font=("Consolas", 11))
            self.text_box.pack(fill="both", expand=True, padx=20, pady=10)

            btn_frame = ctk.CTkFrame(self.top, fg_color="transparent")
            btn_frame.pack(fill="x", padx=20, pady=(5, 15))
            ctk.CTkButton(btn_frame, text="📋 Copy to Clipboard", fg_color="#10B981", command=self.copy_to_clipboard).pack(side="left", padx=(0, 10))
            ctk.CTkButton(btn_frame, text="💾 Save Log File", command=self.save_log_file).pack(side="left")
            self.status_lbl = ctk.CTkLabel(btn_frame, text="", text_color="#10B981")
            self.status_lbl.pack(side="left", padx=15)
        else:
            self.top = ctk.Toplevel(parent)
            self.top.title("Diagnostics & Bug Reporter")
            self.top.geometry("680x480")
            self.text_box = ctk.Text(self.top, font=("Consolas", 9))
            self.text_box.pack(fill="both", expand=True, padx=15, pady=5)
            btn_frame = ttk.Frame(self.top)
            btn_frame.pack(fill="x", padx=15, pady=10)
            ttk.Button(btn_frame, text="Copy to Clipboard", command=self.copy_to_clipboard).pack(side="left", padx=5)
            ttk.Button(btn_frame, text="Save Log File", command=self.save_log_file).pack(side="left")
            self.status_lbl = ttk.Label(btn_frame, text="")
            self.status_lbl.pack(side="left", padx=10)
        self.populate_report()

    def populate_report(self) -> None:
        report_content = diagnostics.build_bug_report()
        self.text_box.delete("1.0", "end")
        self.text_box.insert("1.0", report_content)

    def copy_to_clipboard(self) -> None:
        report_content = diagnostics.build_bug_report()
        self.top.clipboard_clear()
        self.top.clipboard_append(report_content)
        msg = "✅ Copied to clipboard!"
        if GUI_MODE == "customtkinter":
            self.status_lbl.configure(text=msg)
        else:
            self.status_lbl.config(text=msg)

    def save_log_file(self) -> None:
        report_content = diagnostics.build_bug_report()
        file_path = ctk.filedialog.asksaveasfilename(
            parent=self.top,
            title="Save Bug Report",
            defaultextension=".txt",
            filetypes=[("Text File", "*.txt"), ("All Files", "*.*")],
        )
        if file_path:
            with open(file_path, "w", encoding="utf-8") as f:
                f.write(report_content)


class EMLConverterApp:
    def __init__(self) -> None:
        if GUI_MODE == "customtkinter":
            ctk.set_appearance_mode("Dark")
            ctk.set_default_color_theme("blue")
            self.root = ctk.CTk()
        else:
            self.root = ctk.Tk()

        self.root.title("EML Archival Studio v14 — Lossless + OCR & AI Index")
        self.root.geometry("860x850")
        self.root.minsize(760, 680)
        self.build_ui()
        self.log(
            f"System initialized. Font: {FONT_LABEL} | DOCX: {DOCX_AVAILABLE} | Pillow: {PIL_AVAILABLE} | AES Crypto: {CRYPTO_AVAILABLE} | Local OCR: {OCR_AVAILABLE}"
        )

    def build_ui(self) -> None:
        if GUI_MODE == "customtkinter":
            self._build_customtkinter_ui()
        else:
            self._build_standard_tk_ui()

    def _build_customtkinter_ui(self) -> None:
        header = ctk.CTkFrame(self.root, corner_radius=12, fg_color="#1E293B")
        header.pack(fill="x", padx=20, pady=(14, 6))

        top_row = ctk.CTkFrame(header, fg_color="transparent")
        top_row.pack(fill="x", padx=15, pady=(10, 2))

        ctk.CTkLabel(
            top_row,
            text="⚡ EML Archival Studio v14 (OCR + AI)",
            font=ctk.CTkFont(size=20, weight="bold"),
            text_color="#F8FAFC",
        ).pack(side="left")

        ctk.CTkButton(
            top_row,
            text="🐛 Bug Reporter",
            width=120,
            height=28,
            fg_color="#DC2626",
            hover_color="#B91C1C",
            command=self.open_bug_reporter,
        ).pack(side="right")

        ctk.CTkLabel(
            header,
            text="Lossless v13 core + optional Local OCR for scanned PDFs & read-only Ollama/API Chronology Index.",
            font=ctk.CTkFont(size=12),
            text_color="#94A3B8",
        ).pack(anchor="w", padx=15, pady=(0, 10))

        container = ctk.CTkFrame(self.root, corner_radius=12)
        container.pack(fill="x", padx=20, pady=5)

        ctk.CTkLabel(container, text="Source EML Directory:", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=15, pady=(8, 2), sticky="w")
        self.in_entry = ctk.CTkEntry(container, placeholder_text="Select folder containing .eml files...", width=480)
        self.in_entry.grid(row=1, column=0, padx=15, pady=(0, 6), sticky="ew")
        ctk.CTkButton(container, text="Browse...", width=100, command=self.select_input_folder).grid(row=1, column=1, padx=15, pady=(0, 6))

        ctk.CTkLabel(container, text="Destination Output Directory:", font=ctk.CTkFont(weight="bold")).grid(row=2, column=0, padx=15, pady=(2, 2), sticky="w")
        self.out_entry = ctk.CTkEntry(container, placeholder_text="Select export folder...", width=480)
        self.out_entry.grid(row=3, column=0, padx=15, pady=(0, 10), sticky="ew")
        ctk.CTkButton(container, text="Browse...", width=100, command=self.select_output_folder).grid(row=3, column=1, padx=15, pady=(0, 10))
        container.columnconfigure(0, weight=1)

        opt_frame = ctk.CTkFrame(self.root, corner_radius=12)
        opt_frame.pack(fill="x", padx=20, pady=5)

        self.merge_pdf_var = ctk.BooleanVar(value=True)
        self.export_docx_var = ctk.BooleanVar(value=False)
        self.export_md_var = ctk.BooleanVar(value=False)
        self.embed_att_var = ctk.BooleanVar(value=True)
        self.embed_img_var = ctk.BooleanVar(value=True)
        self.skip_sigs_var = ctk.BooleanVar(value=True)
        self.dedup_pdfs_var = ctk.BooleanVar(value=False)
        self.include_pdf_text_var = ctk.BooleanVar(value=True)
        self.save_atts_var = ctk.BooleanVar(value=True)
        self.split_monthly_var = ctk.BooleanVar(value=False)
        self.recursive_scan_var = ctk.BooleanVar(value=True)
        self.use_ocr_var = ctk.BooleanVar(value=False)
        self.run_ai_var = ctk.BooleanVar(value=False)
        self.use_ocr_var = ctk.BooleanVar(value=False)
        self.run_ai_var = ctk.BooleanVar(value=False)

        ctk.CTkCheckBox(opt_frame, text="Master Chronological PDF", variable=self.merge_pdf_var).grid(row=0, column=0, padx=14, pady=6, sticky="w")
        ctk.CTkCheckBox(opt_frame, text="Compact DOCX (.docx)", variable=self.export_docx_var).grid(row=0, column=1, padx=14, pady=6, sticky="w")
        ctk.CTkCheckBox(opt_frame, text="Lightweight Markdown (.md)", variable=self.export_md_var).grid(row=0, column=2, padx=14, pady=6, sticky="w")

        ctk.CTkCheckBox(opt_frame, text="Attach PDFs Right After Email", variable=self.embed_att_var).grid(row=1, column=0, padx=14, pady=6, sticky="w")
        ctk.CTkCheckBox(opt_frame, text="Attach Standalone Images", variable=self.embed_img_var).grid(row=1, column=1, padx=14, pady=6, sticky="w")
        ctk.CTkCheckBox(opt_frame, text="Skip Inline Sig Logos (SHA-256)", variable=self.skip_sigs_var).grid(row=1, column=2, padx=14, pady=6, sticky="w")

        ctk.CTkCheckBox(opt_frame, text="Deduplicate Repeat PDFs (Smaller)", variable=self.dedup_pdfs_var).grid(row=2, column=0, padx=14, pady=6, sticky="w")
        ctk.CTkCheckBox(opt_frame, text="Include PDF Text in DOCX/MD", variable=self.include_pdf_text_var).grid(row=2, column=1, padx=14, pady=6, sticky="w")
        ctk.CTkCheckBox(opt_frame, text="Save /attachments/ Subfolder", variable=self.save_atts_var).grid(row=2, column=2, padx=14, pady=6, sticky="w")

        ctk.CTkCheckBox(opt_frame, text="Split Output by Month (AI-Safe Volumes)", variable=self.split_monthly_var).grid(row=3, column=0, columnspan=2, padx=14, pady=4, sticky="w")
        ctk.CTkCheckBox(opt_frame, text="Include Subfolders (Recursive)", variable=self.recursive_scan_var).grid(row=3, column=2, padx=14, pady=4, sticky="w")
        ctk.CTkCheckBox(opt_frame, text="Local OCR for Scanned PDFs (DOCX/MD)", variable=self.use_ocr_var).grid(row=4, column=0, columnspan=2, padx=14, pady=(4, 8), sticky="w")
        ctk.CTkCheckBox(opt_frame, text="AI Chronology Index (.md)", variable=self.run_ai_var).grid(row=4, column=2, padx=14, pady=(4, 8), sticky="w")

        ai_frame = ctk.CTkFrame(self.root, corner_radius=12)
        ai_frame.pack(fill="x", padx=20, pady=4)
        ctk.CTkLabel(ai_frame, text="AI Endpoint (Ollama / OpenAI-Compatible):", font=ctk.CTkFont(size=11, weight="bold")).grid(row=0, column=0, padx=12, pady=(6, 2), sticky="w")
        ctk.CTkLabel(ai_frame, text="Model:", font=ctk.CTkFont(size=11, weight="bold")).grid(row=0, column=1, padx=8, pady=(6, 2), sticky="w")
        ctk.CTkLabel(ai_frame, text="API Key (optional):", font=ctk.CTkFont(size=11, weight="bold")).grid(row=0, column=2, padx=12, pady=(6, 2), sticky="w")

        self.ai_endpoint_entry = ctk.CTkEntry(ai_frame, width=330)
        self.ai_endpoint_entry.insert(0, "http://localhost:11434/api/generate")
        self.ai_endpoint_entry.grid(row=1, column=0, padx=12, pady=(0, 8), sticky="ew")

        self.ai_model_entry = ctk.CTkEntry(ai_frame, width=150)
        self.ai_model_entry.insert(0, "llama3.1")
        self.ai_model_entry.grid(row=1, column=1, padx=8, pady=(0, 8), sticky="ew")

        self.ai_key_entry = ctk.CTkEntry(ai_frame, placeholder_text="Leave blank for local Ollama", show="*", width=200)
        self.ai_key_entry.grid(row=1, column=2, padx=12, pady=(0, 8), sticky="ew")
        ai_frame.columnconfigure(0, weight=2)
        ai_frame.columnconfigure(1, weight=1)
        ai_frame.columnconfigure(2, weight=1)

        self.prog_bar = ctk.CTkProgressBar(self.root)
        self.prog_bar.set(0)
        self.prog_bar.pack(fill="x", padx=20, pady=(10, 6))

        self.btn_run = ctk.CTkButton(
            self.root,
            text="🚀 Start Batch Extraction",
            height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            command=self.start_processing_thread,
        )
        self.btn_run.pack(fill="x", padx=20, pady=4)

        self.console = ctk.CTkTextbox(self.root, corner_radius=10, font=("Consolas", 11))
        self.console.pack(fill="both", expand=True, padx=20, pady=(6, 14))

    def _build_standard_tk_ui(self) -> None:
        frame = ttk.Frame(self.root, padding="15")
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="EML Archival Studio v13", font=("Segoe UI", 16, "bold")).pack(anchor="w")
        self.in_entry = ttk.Entry(frame)
        self.in_entry.pack(fill="x", pady=2)
        ttk.Button(frame, text="Browse Input", command=self.select_input_folder).pack(anchor="e")
        self.out_entry = ttk.Entry(frame)
        self.out_entry.pack(fill="x", pady=2)
        ttk.Button(frame, text="Browse Output", command=self.select_output_folder).pack(anchor="e")
        self.merge_pdf_var = ctk.BooleanVar(value=True)
        self.export_docx_var = ctk.BooleanVar(value=False)
        self.export_md_var = ctk.BooleanVar(value=False)
        self.embed_att_var = ctk.BooleanVar(value=True)
        self.embed_img_var = ctk.BooleanVar(value=True)
        self.skip_sigs_var = ctk.BooleanVar(value=True)
        self.dedup_pdfs_var = ctk.BooleanVar(value=False)
        self.include_pdf_text_var = ctk.BooleanVar(value=True)
        self.save_atts_var = ctk.BooleanVar(value=True)
        self.split_monthly_var = ctk.BooleanVar(value=False)
        self.recursive_scan_var = ctk.BooleanVar(value=True)
        self.btn_run = ttk.Button(frame, text="Start Batch Extraction", command=self.start_processing_thread)
        self.btn_run.pack(fill="x", pady=8)
        self.console = ctk.Text(frame, height=14, font=("Consolas", 9))
        self.console.pack(fill="both", expand=True)

    def _ui_log(self, entry: str) -> None:
        self.console.insert("end", f"{entry}\n")
        self.console.see("end")

    def log(self, text: str) -> None:
        entry = diagnostics.log(text)
        self.root.after(0, self._ui_log, entry)

    def set_progress(self, val: float) -> None:
        if GUI_MODE == "customtkinter":
            self.root.after(0, self.prog_bar.set, max(0.0, min(1.0, val)))

    def open_bug_reporter(self) -> None:
        BugReportWindow(self.root)

    def select_input_folder(self) -> None:
        path = ctk.filedialog.askdirectory(title="Select Folder Containing EML Files")
        if path:
            self.in_entry.delete(0, "end")
            self.in_entry.insert(0, path)

    def select_output_folder(self) -> None:
        path = ctk.filedialog.askdirectory(title="Select Destination Output Folder")
        if path:
            self.out_entry.delete(0, "end")
            self.out_entry.insert(0, path)

    def start_processing_thread(self) -> None:
        in_dir = self.in_entry.get().strip()
        out_dir = self.out_entry.get().strip()
        if not in_dir or not os.path.isdir(in_dir):
            self.log("❌ Error: Valid source directory required.")
            return
        if not out_dir:
            self.log("❌ Error: Valid destination directory required.")
            return

        opts = {
            "merge_pdf": self.merge_pdf_var.get(),
            "export_docx": self.export_docx_var.get(),
            "export_md": self.export_md_var.get(),
            "embed_atts": self.embed_att_var.get(),
            "embed_images": self.embed_img_var.get(),
            "skip_sigs": self.skip_sigs_var.get(),
            "dedup_pdfs": self.dedup_pdfs_var.get(),
            "include_pdf_text": self.include_pdf_text_var.get(),
            "save_attachments": self.save_atts_var.get(),
            "split_monthly": self.split_monthly_var.get(),
            "recursive_scan": self.recursive_scan_var.get(),
            "use_ocr": self.use_ocr_var.get(),
            "run_ai_index": self.run_ai_var.get(),
            "ai_endpoint": self.ai_endpoint_entry.get().strip() if hasattr(self, "ai_endpoint_entry") else "http://localhost:11434/api/generate",
            "ai_model": self.ai_model_entry.get().strip() if hasattr(self, "ai_model_entry") else "llama3.1",
            "ai_api_key": self.ai_key_entry.get().strip() if hasattr(self, "ai_key_entry") else "",
        }
        self.btn_run.configure(state="disabled")
        threading.Thread(target=self._worker, args=(in_dir, out_dir, opts), daemon=True).start()

    def _worker(self, in_dir: str, out_dir: str, opts: Dict[str, Any]) -> None:
        try:
            run_eml_batch(in_dir, out_dir, opts, self.log, self.set_progress)
        except Exception as e:
            diagnostics.record_error(e, context="Batch Pipeline Orchestration")
            self.log(f"❌ Critical Pipeline Failure: {str(e)}")
            self.root.after(0, self.open_bug_reporter)
        finally:
            self.root.after(0, lambda: self.btn_run.configure(state="normal"))
            diagnostics.active_file = None

    def run(self) -> None:
        self.root.mainloop()


if __name__ == "__main__":
    app = EMLConverterApp()
    app.run()
