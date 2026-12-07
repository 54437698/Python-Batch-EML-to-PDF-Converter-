# Python-Batch-EML-to-PDF-Converter- Free open source code. Help yourselves.
 convert email eml files to PDF use as single files or batches of EML into 1 long PDF file. automatically adds attachments in chronological order.
 ### Core Architecture &amp; Capabilities

1. **Modern MIME Traversal &amp; Header Handling**:
  * Uses `email.policy.default` to instantiate `EmailMessage`.
  * Automatically handles character encodings and extracts all recipient metadata: **From**, **To**, **CC**, and **BCC**.
  * Parses dates safely using UTC normalisation (`.astimezone(datetime.timezone.utc)`) with fallbacks against corrupt headers to ensure accurate chronological sequencing across global time zones[7].
2. **CID Inline Image Resolution &amp; Attachments**:
  * Identifies MIME inline image subparts with `Content-ID` headers and maps them to Base64 Data URIs (`data:image/{subtype};base64,...`).
  * Iterates non-text payloads via `msg.iter_attachments()`, saving attachments to disk prefixed with chronological indexes.
  * Detects attached PDF files and automatically merges them directly into the chronological document stream using `pypdf.PdfMerger`.
3. **Platypus Vector Layout &amp; Dynamic Pagination**:
  * Builds clean metadata header tables and formatted message bodies with ReportLab Platypus flowables.
  * Implements a two-pass `NumberedCanvas` that intercepts canvas page builds and dynamically stamps `"Page X of Y"` across every page.
4. **Sleek Modern Desktop GUI**:
  * Implements a modern dark-themed interface with folder pickers, progress bars, and multi-threaded batch execution to keep the UI smooth and responsive.
  * If you use this software, you do so at your own risk. I take absolutely no responsibility for your computer self-destructing or anything else.
MIT License

Copyright (c) 2026 J BOOTH

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
---

### Installation Requirements

Run the following in your terminal or command prompt:

```
pip install reportlab pypdf customtkinter

```

*(Note: If* *customtkinter* *is not installed, the application automatically falls back to standard* *tkinter.ttk* *).*


import sys
import traceback

def crash_guard():
    """Catches any launch errors and prevents the window from closing abruptly on Windows."""
    try:
        import base64
        import datetime
        import html
        import io
        import os
        import platform
        import re
        import threading
        from pathlib import Path
        from typing import Any, Dict, List, Optional

        # Check third-party imports
        missing_pkgs = []
        try:
            from PIL import Image as PILImage
        except ImportError:
            missing_pkgs.append("pillow")

        try:
            import reportlab
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import letter
            from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
            from reportlab.lib.units import mm, inch
            from reportlab.pdfgen import canvas
            from reportlab.platypus import HRFlowable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle, Image as RLImage
        except ImportError as e:
            missing_pkgs.append(f"reportlab ({e})")

        # PyPDF compatibility (modern pypdf uses PdfWriter and PdfReader)
        PdfMergerClass = None
        PdfReaderClass = None
        try:
            import pypdf
            try:
                from pypdf import PdfWriter, PdfReader
                PdfMergerClass = PdfWriter
                PdfReaderClass = PdfReader
            except ImportError:
                from pypdf import PdfMerger, PdfReader
                PdfMergerClass = PdfMerger
                PdfReaderClass = PdfReader
        except ImportError:
            try:
                import PyPDF2
                from PyPDF2 import PdfMerger, PdfReader
                PdfMergerClass = PdfMerger
                PdfReaderClass = PdfReader
            except ImportError as e:
                missing_pkgs.append(f"pypdf ({e})")

        # GUI detection
        has_customtkinter = False
        try:
            import customtkinter as ctk
            has_customtkinter = True
        except ImportError:
            pass

        try:
            import tkinter as tk
            from tkinter import ttk, filedialog, messagebox
        except ImportError as e:
            print("\n=======================================================")
            print("CRITICAL: Python Tkinter is not installed on this system!")
            print("=======================================================")
            input("Press Enter to exit...")
            sys.exit(1)

        if missing_pkgs:
            print("\n=======================================================")
            print("MISSING REQUIRED PACKAGES DETECTED:")
            for pkg in missing_pkgs:
                print(f" - {pkg}")
            print("\nPlease open Command Prompt (cmd.exe) and run:")
            print("    pip install reportlab pypdf pillow customtkinter")
            print("=======================================================")
            try:
                root = tk.Tk()
                root.withdraw()
                messagebox.showerror(
                    "Missing Packages",
                    "Missing required packages:\n\n"
                    + "\n".join(missing_pkgs)
                    + "\n\nPlease run in Command Prompt:\npip install reportlab pypdf pillow customtkinter"
                )
                root.destroy()
            except Exception:
                pass
            input("Press Enter to exit...")
            sys.exit(1)

        # Standard Library Email Modules
        import email
        from email import policy
        from email.message import EmailMessage
        from email.utils import parsedate_to_datetime

        GUI_MODE = "customtkinter" if has_customtkinter else "tkinter"

        # Diagnostics & Bug Reporting Logger
        class DiagnosticLogger:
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
                ctk_ver = getattr(ctk, "__version__", "Native Tkinter fallback") if has_customtkinter else "None"
                report = [
                    "==================================================",
                    "        EML ARCHIVAL STUDIO - BUG REPORT          ",
                    "==================================================",
                    f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                    "",
                    "--- SYSTEM & ENVIRONMENT ---",
                    f"OS: {platform.system()} {platform.release()} (Version: {platform.version()})",
                    f"Architecture: {platform.machine()}",
                    f"Python Version: {platform.python_version()} ({sys.executable})",
                    f"File System Encoding: {sys.getfilesystemencoding()}",
                    f"Default Encoding: {sys.getdefaultencoding()}",
                    "",
                    "--- LIBRARY VERSIONS ---",
                    f"ReportLab: {getattr(reportlab, '__version__', 'Unknown')}",
                    f"PyPDF: {getattr(pypdf, '__version__', 'Unknown')}",
                    f"GUI Engine: {GUI_MODE} (CustomTkinter: {ctk_ver})",
                    "",
                    "--- ACTIVE CONTEXT ---",
                    f"Processing File: {self.active_file or 'None'}",
                    "",
                    "--- RECENT EXECUTION LOGS ---"
                ]
                report.extend(self.logs[-40:] if self.logs else ["No execution logs recorded."])
                report.extend([
                    "",
                    "--- LATEST CRASH / EXCEPTION TRACE ---",
                    self.last_error_trace or "No critical exception recorded."
                ])
                return "\n".join(report)

        diagnostics = DiagnosticLogger()

        # Two-Pass Numbered Canvas for "Page X of Y"
        class NumberedCanvas(canvas.Canvas):
            def __init__(self, *args: Any, **kwargs: Any) -> None:
                super().__init__(*args, **kwargs)
                self._saved_page_states: List[Dict[str, Any]] = []

            def showPage(self) -> None:
                self._saved_page_states.append(dict(self.__dict__))
                self._startPage()

            def save(self) -> None:
                num_pages = len(self._saved_page_states)
                for state in self._saved_page_states:
                    self.__dict__.update(state)
                    self.draw_page_number(num_pages)
                    super().showPage()
                super().save()

            def draw_page_number(self, page_count: int) -> None:
                self.saveState()
                self.setFont("Helvetica", 8)
                self.setFillColor(colors.HexColor("#718096"))
                footer_text = f"Page {self._pageNumber} of {page_count}"
                self.drawRightString(200 * mm, 12 * mm, footer_text)
                self.setStrokeColor(colors.HexColor("#CBD5E0"))
                self.setLineWidth(0.5)
                self.line(15 * mm, 16 * mm, 200 * mm, 16 * mm)
                self.restoreState()

        # EML Extraction Engine
        class EMLProcessor:
            def __init__(self, output_dir: Path) -> None:
                self.output_dir = output_dir
                self.output_dir.mkdir(parents=True, exist_ok=True)
                self.attachments_dir = self.output_dir / "attachments"
                self.attachments_dir.mkdir(parents=True, exist_ok=True)
                self.temp_pdf_dir = self.output_dir / "_temp_converted_att"
                self.temp_pdf_dir.mkdir(parents=True, exist_ok=True)

            def parse_header_date(self, msg: EmailMessage) -> datetime.datetime:
                raw_date = msg.get("Date")
                if raw_date:
                    try:
                        dt = msg.get("Date").datetime
                        if dt:
                            if dt.tzinfo is None:
                                dt = dt.replace(tzinfo=datetime.timezone.utc)
                            return dt.astimezone(datetime.timezone.utc)
                    except (AttributeError, ValueError, TypeError) as ex:
                        diagnostics.log(f"Notice: Standard date parsing fallback on '{raw_date}': {ex}")
                        try:
                            dt = parsedate_to_datetime(str(raw_date))
                            if dt.tzinfo is None:
                                dt = dt.replace(tzinfo=datetime.timezone.utc)
                            return dt.astimezone(datetime.timezone.utc)
                        except Exception:
                            pass
                return datetime.datetime(1970, 1, 1, 0, 0, 0, tzinfo=datetime.timezone.utc)

            def process_cid_images(self, msg: EmailMessage, html_body: str) -> str:
                for part in msg.walk():
                    content_id = part.get("Content-ID")
                    if content_id:
                        cid = content_id.strip("<>")
                        if part.get_content_maintype() == "image":
                            subtype = part.get_content_subtype()
                            raw_bytes = part.get_payload(decode=True)
                            if raw_bytes:
                                b64_data = base64.b64encode(raw_bytes).decode("ascii")
                                data_uri = f"data:image/{subtype};base64,{b64_data}"
                                html_body = re.sub(
                                    rf'src=["\']cid:{re.escape(cid)}["\']',
                                    f'src="{data_uri}"',
                                    html_body,
                                    flags=re.IGNORECASE
                                )
                return html_body

            def sanitize_body_text(self, text: str) -> str:
                """Thoroughly scrubs raw PDF binary objects, postscript bytecode, and Base64 leaks."""
                if not text:
                    return ""

                # 1. Strip raw PDF structural object blocks: %PDF-... to trailer/%%EOF or endstream
                cleaned = re.sub(r"(?s)%PDF-\d\.\d.*?(?:%%EOF|\Z)", "\n[... Spliced Attached PDF Document Omitted from Body ...]\n", text)
                cleaned = re.sub(r"(?s)\b\d+\s+\d+\s+obj\b.*?endobj", "", cleaned)
                cleaned = re.sub(r"(?s)\bstream\b.*?\bendstream\b", "", cleaned)
                cleaned = re.sub(r"(?s)<<.*?>>", "", cleaned)
                cleaned = re.sub(r"(?s)\bxref\b.*?(?:trailer|\Z)", "", cleaned)

                lines = []
                base64_run_count = 0
                for line in cleaned.splitlines():
                    stripped = line.strip()

                    # Header noise from embedded MIME boundaries
                    if stripped.startswith(("Content-Type:", "Content-Transfer-Encoding:", "Content-Disposition:")):
                        continue
                    if re.match(r"^--+[a-zA-Z0-9_\-\.]+--?$", stripped):
                        continue

                    # Raw base64 binary block detection (long continuous alphanumeric string)
                    if len(stripped) > 55 and re.match(r"^[A-Za-z0-9+/=]{55,}$", stripped):
                        base64_run_count += 1
                        if base64_run_count == 1:
                            lines.append("[... Embedded Binary Attachment Data Spliced Separately ...]")
                        continue
                    else:
                        base64_run_count = 0
                        # Skip lone postscript / PDF residual tokens
                        if stripped in ["endobj", "endstream", "xref", "trailer", "startxref"]:
                            continue
                        lines.append(line)

                return "\n".join(lines)

            def extract_eml_data(self, eml_path: Path) -> Dict[str, Any]:
                diagnostics.active_file = eml_path.name
                with open(eml_path, "rb") as fp:
                    msg: EmailMessage = email.message_from_binary_file(fp, policy=policy.default)

                sent_date = self.parse_header_date(msg)
                subject = str(msg.get("Subject", "No Subject"))
                sender = str(msg.get("From", "Unknown Sender"))
                to_recipients = str(msg.get("To", "Unknown Recipient"))
                cc_recipients = str(msg.get("Cc", ""))
                bcc_recipients = str(msg.get("Bcc", ""))

                # Extract textual body
                body_part = msg.get_body(preferencelist=("html", "plain"))
                body_text = ""
                is_html = False

                if body_part:
                    content = body_part.get_content()
                    if body_part.get_content_subtype() == "html":
                        is_html = True
                        body_text = self.process_cid_images(msg, str(content))
                    else:
                        body_text = str(content)

                # Thorough attachment discovery across all MIME parts
                extracted_attachments: List[Dict[str, Any]] = []
                seen_payloads = set()

                for part in msg.walk():
                    if part.is_multipart():
                        continue
                    if body_part and part == body_part:
                        continue

                    content_disposition = str(part.get("Content-Disposition", "")).lower()
                    filename = part.get_filename()
                    content_type = part.get_content_type().lower()

                    is_att = (
                        "attachment" in content_disposition
                        or "inline" in content_disposition
                        or filename is not None
                        or content_type.startswith("image/")
                        or content_type == "application/pdf"
                        or content_type == "application/octet-stream"
                    )

                    if not is_att and (content_type in ["text/plain", "text/html"]):
                        continue

                    payload_bytes = part.get_payload(decode=True)
                    if not payload_bytes or len(payload_bytes) == 0:
                        continue

                    # If no filename, inspect magic bytes
                    if not filename:
                        if payload_bytes.startswith(b"%PDF"):
                            filename = f"attachment_{len(extracted_attachments)+1}.pdf"
                        elif payload_bytes.startswith(b"\xff\xd8\xff"):
                            filename = f"attachment_{len(extracted_attachments)+1}.jpg"
                        elif payload_bytes.startswith(b"\x89PNG"):
                            filename = f"attachment_{len(extracted_attachments)+1}.png"
                        else:
                            ext = part.get_content_subtype() or "bin"
                            filename = f"attachment_{len(extracted_attachments)+1}.{ext}"

                    payload_hash = hash(payload_bytes[:256])
                    if payload_hash in seen_payloads:
                        continue
                    seen_payloads.add(payload_hash)

                    extracted_attachments.append({
                        "filename": filename,
                        "mime_type": content_type,
                        "size_bytes": len(payload_bytes),
                        "bytes": payload_bytes,
                        "timestamp": sent_date,
                        "source_eml": eml_path.name
                    })

                return {
                    "path": eml_path,
                    "subject": subject,
                    "from": sender,
                    "to": to_recipients,
                    "cc": cc_recipients,
                    "bcc": bcc_recipients,
                    "date": sent_date,
                    "body": self.sanitize_body_text(body_text),
                    "is_html": is_html,
                    "attachments": extracted_attachments
                }

            def convert_image_to_pdf_page(self, img_path: Path, output_pdf_path: Path, att_name: str) -> None:
                """Renders an image attachment onto a standardized letter-sized PDF page with an Exhibit banner."""
                doc = SimpleDocTemplate(
                    str(output_pdf_path),
                    pagesize=letter,
                    leftMargin=15 * mm,
                    rightMargin=15 * mm,
                    topMargin=15 * mm,
                    bottomMargin=15 * mm
                )
                styles = getSampleStyleSheet()
                banner_style = ParagraphStyle(
                    "ExBanner",
                    fontName="Helvetica-Bold",
                    fontSize=11,
                    leading=14,
                    textColor=colors.HexColor("#1E293B")
                )

                story = [
                    Paragraph(f"<b>EXHIBIT ATTACHMENT:</b> {html.escape(att_name)}", banner_style),
                    Spacer(1, 4),
                    HRFlowable(width="100%", thickness=1, color=colors.HexColor("#CBD5E0")),
                    Spacer(1, 10)
                ]

                with PILImage.open(img_path) as pil_img:
                    w, h = pil_img.size

                max_w = 7.0 * inch
                max_h = 9.0 * inch
                ratio = min(max_w / w, max_h / h, 1.0)
                scaled_w = w * ratio
                scaled_h = h * ratio

                story.append(RLImage(str(img_path), width=scaled_w, height=scaled_h))
                doc.build(story)

            def generate_notice_pdf(self, output_pdf_path: Path, att_name: str, notice_text: str) -> None:
                """Generates an Exhibit Notice sheet when an attachment cannot be directly unpacked/merged."""
                doc = SimpleDocTemplate(
                    str(output_pdf_path),
                    pagesize=letter,
                    leftMargin=20 * mm,
                    rightMargin=20 * mm,
                    topMargin=25 * mm,
                    bottomMargin=25 * mm
                )
                styles = getSampleStyleSheet()
                title_style = ParagraphStyle(
                    "NoticeTitle",
                    parent=styles["Heading1"],
                    fontName="Helvetica-Bold",
                    fontSize=14,
                    leading=18,
                    textColor=colors.HexColor("#DC2626")
                )
                body_style = ParagraphStyle(
                    "NoticeBody",
                    fontName="Helvetica",
                    fontSize=10,
                    leading=15,
                    textColor=colors.HexColor("#334155")
                )

                story = [
                    Paragraph("⚠️ EXHIBIT ATTACHMENT NOTICE", title_style),
                    Spacer(1, 6),
                    HRFlowable(width="100%", thickness=1, color=colors.HexColor("#DC2626")),
                    Spacer(1, 12),
                    Paragraph(f"<b>Attachment Name:</b> {html.escape(att_name)}", body_style),
                    Spacer(1, 8),
                    Paragraph(html.escape(notice_text), body_style),
                    Spacer(1, 12),
                    Paragraph("<i>Note: The standalone file has been preserved in the /attachments folder.</i>", body_style)
                ]
                doc.build(story)

            def append_pdf_attachment(self, merger: Any, pdf_file: Path, att_name: str) -> None:
                """Safely appends a PDF attachment directly into the master stream (Approach A: True Page Splicing)."""
                try:
                    if PdfReaderClass is None:
                        merger.append(str(pdf_file))
                        return

                    reader = PdfReaderClass(str(pdf_file))
                    if reader.is_encrypted:
                        # Attempt empty string decryption (covers court forms & read-only permission encrypted PDFs)
                        decrypted = reader.decrypt("")
                        if decrypted == 0:
                            diagnostics.log(f"Notice: PDF '{att_name}' is password-encrypted. Generating Exhibit Notice.")
                            notice_path = self.temp_pdf_dir / f"notice_{att_name}.pdf"
                            self.generate_notice_pdf(
                                notice_path,
                                att_name,
                                "This PDF document is encrypted with a secret password and could not be appended into the continuous page stream. "
                                "Please refer to the original standalone file preserved in the attachments directory."
                            )
                            merger.append(str(notice_path))
                            return

                    # True Page Splicing: Appends all original vector pages with layout, stamps, seals, and text intact
                    merger.append(reader)
                except Exception as ex:
                    diagnostics.record_error(ex, f"Appending PDF {att_name}")
                    notice_path = self.temp_pdf_dir / f"notice_err_{att_name}.pdf"
                    self.generate_notice_pdf(
                        notice_path,
                        att_name,
                        f"An error occurred while attempting to append this PDF: {str(ex)}. "
                        "The raw file remains available in the attachments directory."
                    )
                    merger.append(str(notice_path))

            def generate_email_pdf(self, email_data: Dict[str, Any], output_pdf_path: Path) -> None:
                diagnostics.active_file = f"{email_data['path'].name} -> PDF"
                doc = SimpleDocTemplate(
                    str(output_pdf_path),
                    pagesize=letter,
                    leftMargin=15 * mm,
                    rightMargin=15 * mm,
                    topMargin=15 * mm,
                    bottomMargin=22 * mm
                )

                styles = getSampleStyleSheet()
                title_style = ParagraphStyle(
                    "EmailHeaderTitle",
                    parent=styles["Heading1"],
                    fontName="Helvetica-Bold",
                    fontSize=15,
                    leading=18,
                    textColor=colors.HexColor("#1A202C")
                )
                label_style = ParagraphStyle(
                    "EmailHeaderLabel",
                    fontName="Helvetica-Bold",
                    fontSize=9,
                    leading=12,
                    textColor=colors.HexColor("#4A5568")
                )
                val_style = ParagraphStyle(
                    "EmailHeaderVal",
                    fontName="Helvetica",
                    fontSize=9,
                    leading=12,
                    textColor=colors.HexColor("#2D3748")
                )
                body_style = ParagraphStyle(
                    "EmailBody",
                    fontName="Helvetica",
                    fontSize=10,
                    leading=14,
                    textColor=colors.HexColor("#1A202C")
                )

                story: List[Any] = [Paragraph("Email Archival Record", title_style), Spacer(1, 8)]

                table_rows = [
                    [Paragraph("Subject:", label_style), Paragraph(html.escape(email_data["subject"]), val_style)],
                    [Paragraph("From:", label_style), Paragraph(html.escape(email_data["from"]), val_style)],
                    [Paragraph("To:", label_style), Paragraph(html.escape(email_data["to"]), val_style)],
                ]
                if email_data["cc"]:
                    table_rows.append([Paragraph("CC:", label_style), Paragraph(html.escape(email_data["cc"]), val_style)])
                if email_data["bcc"]:
                    table_rows.append([Paragraph("BCC:", label_style), Paragraph(html.escape(email_data["bcc"]), val_style)])
                
                table_rows.append([
                    Paragraph("Date (UTC):", label_style),
                    Paragraph(email_data["date"].strftime("%Y-%m-%d %H:%M:%S UTC"), val_style)
                ])

                if email_data["attachments"]:
                    att_labels = []
                    for a in email_data["attachments"]:
                        kb = a['size_bytes'] / 1024
                        att_labels.append(f"{a['filename']} ({kb:.1f} KB)")
                    att_names = ", ".join(att_labels)
                    table_rows.append([Paragraph("Attachments:", label_style), Paragraph(html.escape(att_names), val_style)])

                header_table = Table(table_rows, colWidths=[25 * mm, 160 * mm])
                header_table.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                    ("TOPPADDING", (0, 0), (-1, -1), 3),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ]))

                story.append(header_table)
                story.append(Spacer(1, 6))
                story.append(HRFlowable(width="100%", thickness=1, color=colors.HexColor("#CBD5E0")))
                story.append(Spacer(1, 10))

                raw_body = email_data["body"]
                if email_data["is_html"]:
                    clean_body = re.sub(r"(?is)<(script|style).*?>.*?(</\1>)", "", raw_body)
                    clean_body = re.sub(r"<br\s*/?>", "\n", clean_body)
                    clean_body = re.sub(r"</p>", "\n\n", clean_body)
                    clean_body = re.sub(r"<[^>]+>", "", clean_body)
                    clean_body = html.unescape(clean_body)
                else:
                    clean_body = raw_body

                for line in clean_body.splitlines():
                    stripped = line.strip()
                    if stripped:
                        story.append(Paragraph(html.escape(stripped), body_style))
                        story.append(Spacer(1, 3))

                doc.build(story, canvasmaker=NumberedCanvas)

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
                        font=ctk.CTkFont(size=18, weight="bold")
                    ).pack(anchor="w", padx=20, pady=(15, 5))

                    self.text_box = ctk.CTkTextbox(self.top, font=("Consolas", 11))
                    self.text_box.pack(fill="both", expand=True, padx=20, pady=10)

                    btn_frame = ctk.CTkFrame(self.top, fg_color="transparent")
                    btn_frame.pack(fill="x", padx=20, pady=(5, 15))

                    ctk.CTkButton(
                        btn_frame,
                        text="📋 Copy to Clipboard",
                        fg_color="#10B981",
                        hover_color="#059669",
                        command=self.copy_to_clipboard
                    ).pack(side="left", padx=(0, 10))

                    ctk.CTkButton(
                        btn_frame,
                        text="💾 Save Log File",
                        command=self.save_log_file
                    ).pack(side="left")

                    self.status_lbl = ctk.CTkLabel(btn_frame, text="", text_color="#10B981")
                    self.status_lbl.pack(side="left", padx=15)
                else:
                    self.top = tk.Toplevel(parent)
                    self.top.title("Diagnostics & Bug Reporter")
                    self.top.geometry("680x480")
                    self.top.grab_set()

                    ttk.Label(self.top, text="System Diagnostics & Bug Reporter", font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=15, pady=10)
                    self.text_box = tk.Text(self.top, font=("Consolas", 9))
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
                if GUI_MODE == "customtkinter":
                    self.text_box.delete("1.0", "end")
                    self.text_box.insert("1.0", report_content)
                else:
                    self.text_box.delete("1.0", "end")
                    self.text_box.insert("1.0", report_content)

            def copy_to_clipboard(self) -> None:
                report_content = diagnostics.build_bug_report()
                self.top.clipboard_clear()
                self.top.clipboard_append(report_content)
                if GUI_MODE == "customtkinter":
                    self.status_lbl.configure(text="✅ Copied to clipboard! Ready to paste into chat.")
                else:
                    self.status_lbl.config(text="Copied to clipboard!")

            def save_log_file(self) -> None:
                report_content = diagnostics.build_bug_report()
                file_path = filedialog.asksaveasfilename(
                    parent=self.top,
                    title="Save Bug Report",
                    defaultextension=".txt",
                    filetypes=[("Text File", "*.txt"), ("Log File", "*.log")]
                )
                if file_path:
                    with open(file_path, "w", encoding="utf-8") as f:
                        f.write(report_content)
                    if GUI_MODE == "customtkinter":
                        self.status_lbl.configure(text=f"✅ Saved to: {Path(file_path).name}")
                    else:
                        self.status_lbl.config(text=f"Saved to: {Path(file_path).name}")

        class EMLConverterApp:
            def __init__(self) -> None:
                if GUI_MODE == "customtkinter":
                    ctk.set_appearance_mode("Dark")
                    ctk.set_default_color_theme("blue")
                    self.root = ctk.CTk()
                else:
                    self.root = tk.Tk()

                self.root.title("EML Archival Studio — PDF Batch Processor")
                self.root.geometry("780x660")
                self.root.minsize(700, 580)

                self.input_folder = ""
                self.output_folder = ""
                self.build_ui()
                self.log(f"System initialized in {GUI_MODE.upper()} mode. Ready.")

            def build_ui(self) -> None:
                if GUI_MODE == "customtkinter":
                    self._build_customtkinter_ui()
                else:
                    self._build_standard_tk_ui()

            def _build_customtkinter_ui(self) -> None:
                header = ctk.CTkFrame(self.root, corner_radius=12, fg_color="#1E293B")
                header.pack(fill="x", padx=20, pady=(15, 8))

                top_row = ctk.CTkFrame(header, fg_color="transparent")
                top_row.pack(fill="x", padx=15, pady=(12, 2))

                ctk.CTkLabel(
                    top_row,
                    text="⚡ EML Archival Studio",
                    font=ctk.CTkFont(family="Segoe UI", size=22, weight="bold"),
                    text_color="#F8FAFC"
                ).pack(side="left")

                self.btn_bug = ctk.CTkButton(
                    top_row,
                    text="🐛 Bug Reporter",
                    width=120,
                    height=30,
                    fg_color="#DC2626",
                    hover_color="#B91C1C",
                    command=self.open_bug_reporter
                )
                self.btn_bug.pack(side="right")

                ctk.CTkLabel(
                    header,
                    text="Extract, sort chronologically, and compile .EML batches into master PDFs with headers & attachments.",
                    font=ctk.CTkFont(family="Segoe UI", size=12),
                    text_color="#94A3B8"
                ).pack(anchor="w", padx=15, pady=(0, 12))

                container = ctk.CTkFrame(self.root, corner_radius=12)
                container.pack(fill="x", padx=20, pady=6)

                ctk.CTkLabel(container, text="Source EML Directory:", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=15, pady=(10, 2), sticky="w")
                self.in_entry = ctk.CTkEntry(container, placeholder_text="Select folder containing .eml files...", width=460)
                self.in_entry.grid(row=1, column=0, padx=15, pady=(0, 8), sticky="ew")
                ctk.CTkButton(container, text="Browse...", width=100, command=self.select_input_folder).grid(row=1, column=1, padx=15, pady=(0, 8))

                ctk.CTkLabel(container, text="Destination PDF Directory:", font=ctk.CTkFont(weight="bold")).grid(row=2, column=0, padx=15, pady=(2, 2), sticky="w")
                self.out_entry = ctk.CTkEntry(container, placeholder_text="Select export folder...", width=460)
                self.out_entry.grid(row=3, column=0, padx=15, pady=(0, 12), sticky="ew")
                ctk.CTkButton(container, text="Browse...", width=100, command=self.select_output_folder).grid(row=3, column=1, padx=15, pady=(0, 12))
                container.columnconfigure(0, weight=1)

                opt_frame = ctk.CTkFrame(self.root, corner_radius=12)
                opt_frame.pack(fill="x", padx=20, pady=5)
                self.merge_pdf_var = tk.BooleanVar(value=True)
                self.embed_att_var = tk.BooleanVar(value=True)
                ctk.CTkCheckBox(opt_frame, text="Compile Master Chronological PDF", variable=self.merge_pdf_var).pack(side="left", padx=20, pady=10)
                ctk.CTkCheckBox(opt_frame, text="Append PDF & Image Attachments to Stream", variable=self.embed_att_var).pack(side="left", padx=20, pady=10)

                self.prog_bar = ctk.CTkProgressBar(self.root)
                self.prog_bar.set(0)
                self.prog_bar.pack(fill="x", padx=20, pady=(12, 6))

                self.btn_run = ctk.CTkButton(
                    self.root,
                    text="🚀 Start Batch Extraction",
                    height=42,
                    font=ctk.CTkFont(size=14, weight="bold"),
                    fg_color="#2563EB",
                    hover_color="#1D4ED8",
                    command=self.start_processing_thread
                )
                self.btn_run.pack(fill="x", padx=20, pady=4)

                self.console = ctk.CTkTextbox(self.root, corner_radius=10, font=("Consolas", 11))
                self.console.pack(fill="both", expand=True, padx=20, pady=(8, 15))

            def _build_standard_tk_ui(self) -> None:
                frame = ttk.Frame(self.root, padding="15")
                frame.pack(fill="both", expand=True)

                header = ttk.Frame(frame)
                header.pack(fill="x", pady=(0, 10))
                ttk.Label(header, text="EML Archival Studio", font=("Segoe UI", 16, "bold")).pack(side="left")
                ttk.Button(header, text="🐛 Bug Reporter", command=self.open_bug_reporter).pack(side="right")

                ttk.Label(frame, text="Input Folder:").pack(anchor="w")
                self.in_entry = ttk.Entry(frame)
                self.in_entry.pack(fill="x", pady=2)
                ttk.Button(frame, text="Browse...", command=self.select_input_folder).pack(anchor="e", pady=2)

                ttk.Label(frame, text="Output Folder:").pack(anchor="w")
                self.out_entry = ttk.Entry(frame)
                self.out_entry.pack(fill="x", pady=2)
                ttk.Button(frame, text="Browse...", command=self.select_output_folder).pack(anchor="e", pady=2)

                self.merge_pdf_var = tk.BooleanVar(value=True)
                self.embed_att_var = tk.BooleanVar(value=True)
                ttk.Checkbutton(frame, text="Compile Master Chronological PDF", variable=self.merge_pdf_var).pack(anchor="w", pady=4)
                ttk.Checkbutton(frame, text="Append PDF & Image Attachments", variable=self.embed_att_var).pack(anchor="w")

                self.btn_run = ttk.Button(frame, text="🚀 Start Batch Extraction", command=self.start_processing_thread)
                self.btn_run.pack(fill="x", pady=10)

                self.console = tk.Text(frame, height=12, font=("Consolas", 9))
                self.console.pack(fill="both", expand=True)

            def log(self, text: str) -> None:
                entry = diagnostics.log(text)
                if GUI_MODE == "customtkinter":
                    self.console.insert("end", f"{entry}\n")
                    self.console.see("end")
                else:
                    self.console.insert("end", f"{entry}\n")
                    self.console.see("end")

            def open_bug_reporter(self) -> None:
                BugReportWindow(self.root)

            def select_input_folder(self) -> None:
                path = filedialog.askdirectory(title="Select Folder Containing EML Files")
                if path:
                    self.input_folder = path
                    self.in_entry.delete(0, "end")
                    self.in_entry.insert(0, path)

            def select_output_folder(self) -> None:
                path = filedialog.askdirectory(title="Select Destination Output Folder")
                if path:
                    self.output_folder = path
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

                if GUI_MODE == "customtkinter":
                    self.btn_run.configure(state="disabled")
                else:
                    self.btn_run.config(state="disabled")

                threading.Thread(target=self.run_batch_process, args=(in_dir, out_dir), daemon=True).start()

            def run_batch_process(self, in_dir: str, out_dir: str) -> None:
                try:
                    in_path = Path(in_dir)
                    out_path = Path(out_dir)
                    processor = EMLProcessor(out_path)

                    eml_files = list(in_path.glob("*.eml"))
                    total = len(eml_files)
                    if total == 0:
                        self.log("⚠️ No .eml files located in the source directory.")
                        return

                    self.log(f"🔍 Discovered {total} .eml files. Beginning parsing...")

                    parsed_emails = []
                    for idx, eml in enumerate(eml_files, start=1):
                        try:
                            email_data = processor.extract_eml_data(eml)
                            parsed_emails.append(email_data)
                        except Exception as ex:
                            trace = diagnostics.record_error(ex, context=f"Parsing {eml.name}")
                            self.log(f"⚠️ Error parsing '{eml.name}'. Logged to Bug Reporter.")

                        if GUI_MODE == "customtkinter":
                            self.prog_bar.set((idx / total) * 0.35)

                    if not parsed_emails:
                        self.log("❌ Failed to parse any valid emails.")
                        self.open_bug_reporter()
                        return

                    parsed_emails.sort(key=lambda x: x["date"])
                    self.log("📅 Emails chronologically sorted.")

                    # Save all attachments to disk with chronological prefixes
                    all_attachments = []
                    for em in parsed_emails:
                        all_attachments.extend(em["attachments"])
                    all_attachments.sort(key=lambda x: x["timestamp"])

                    for idx, att in enumerate(all_attachments, start=1):
                        try:
                            time_str = att["timestamp"].strftime("%Y%m%d_%H%M%S")
                            clean_name = re.sub(r'[\\/*?:"<>|]', "_", att["filename"])
                            target_file = processor.attachments_dir / f"{idx:03d}_{time_str}_{clean_name}"
                            with open(target_file, "wb") as f:
                                f.write(att["bytes"])
                            att["saved_path"] = target_file
                        except Exception as ex:
                            diagnostics.record_error(ex, context=f"Saving attachment {att.get('filename')}")

                    self.log(f"📎 Extracted & indexed {len(all_attachments)} attachments to /attachments folder.")

                    individual_pdfs = []
                    merger = PdfMergerClass() if self.merge_pdf_var.get() else None

                    for idx, em in enumerate(parsed_emails, start=1):
                        try:
                            time_str = em["date"].strftime("%Y%m%d_%H%M%S")
                            clean_subj = re.sub(r'[\\/*?:"<>|]', "_", em["subject"])[:40]
                            pdf_filename = f"{idx:03d}_{time_str}_{clean_subj}.pdf"
                            pdf_target = out_path / pdf_filename

                            processor.generate_email_pdf(em, pdf_target)
                            individual_pdfs.append(pdf_target)

                            if merger:
                                # 1. Append the email transcript (clean header & body)
                                merger.append(str(pdf_target))
                                
                                # 2. Approach A: True Page Splicing for Attached PDFs & Image Exhibits
                                if self.embed_att_var.get():
                                    for att in em["attachments"]:
                                        if "saved_path" not in att:
                                            continue
                                        
                                        saved_file = att["saved_path"]
                                        lower_name = att["filename"].lower()
                                        mime = att["mime_type"].lower()

                                        # If it's a PDF: Splice the actual original vector pages directly
                                        if lower_name.endswith(".pdf") or "pdf" in mime:
                                            processor.append_pdf_attachment(merger, saved_file, att["filename"])

                                        # If it's an image exhibit (JPG, PNG, TIFF): Splice scaled exhibit page
                                        elif lower_name.endswith((".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff")) or "image" in mime:
                                            try:
                                                temp_img_pdf = processor.temp_pdf_dir / f"img_{att['filename']}.pdf"
                                                processor.convert_image_to_pdf_page(saved_file, temp_img_pdf, att["filename"])
                                                merger.append(str(temp_img_pdf))
                                            except Exception as img_err:
                                                diagnostics.record_error(img_err, f"Converting image {att['filename']}")

                            self.log(f"[{idx}/{total}] Generated: {pdf_filename}")
                        except Exception as ex:
                            diagnostics.record_error(ex, context=f"Compiling PDF for {em['subject']}")
                            self.log(f"⚠️ Error rendering PDF for '{em['subject']}'. Logged to Bug Reporter.")

                        if GUI_MODE == "customtkinter":
                            self.prog_bar.set(0.35 + (idx / total) * 0.55)

                    if merger:
                        master_pdf_path = out_path / "00_Master_Chronological_Archive.pdf"
                        with open(master_pdf_path, "wb") as fout:
                            merger.write(fout)
                        merger.close()
                        self.log(f"🎉 Master Archive compiled: {master_pdf_path.name}")

                    if GUI_MODE == "customtkinter":
                        self.prog_bar.set(1.0)
                    self.log("✅ Batch processing completed successfully!")

                except Exception as e:
                    trace = diagnostics.record_error(e, context="Batch Pipeline Orchestration")
                    self.log(f"❌ Critical Pipeline Failure: {str(e)}")
                    self.open_bug_reporter()
                finally:
                    if GUI_MODE == "customtkinter":
                        self.btn_run.configure(state="normal")
                    else:
                        self.btn_run.config(state="normal")
                    diagnostics.active_file = None

            def run(self) -> None:
                self.root.mainloop()

        app = EMLConverterApp()
        app.run()

    except Exception as e:
        print("\n=======================================================")
        print("CRITICAL LAUNCH ERROR CAUGHT BY CRASH-GUARD")
        print("=======================================================")
        traceback.print_exc()
        print("=======================================================")
        input("Press Enter to exit...")

if __name__ == "__main__":
    crash_guard()
