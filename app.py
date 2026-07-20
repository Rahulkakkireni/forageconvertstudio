from __future__ import annotations

import json
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
import uuid
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Iterable

from flask import Flask, jsonify, request, send_from_directory
from werkzeug.utils import secure_filename

try:
    from PIL import Image, ImageOps
except Exception:  # pragma: no cover
    Image = None
    ImageOps = None

try:
    from rapidocr_onnxruntime import RapidOCR
except Exception:  # pragma: no cover
    RapidOCR = None

try:
    from pypdf import PdfReader, PdfWriter
except Exception:  # pragma: no cover - surfaced through health endpoint
    PdfReader = None
    PdfWriter = None

try:
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import letter
except Exception:  # pragma: no cover
    canvas = None
    letter = None

try:
    import fitz
except Exception:  # pragma: no cover
    fitz = None

try:
    from pdf2docx import Converter as PdfToDocxConverter
except Exception:  # pragma: no cover
    PdfToDocxConverter = None

try:
    from pptx import Presentation
    from pptx.util import Inches
except Exception:  # pragma: no cover
    Presentation = None
    Inches = None

try:
    import pandas as pd
except Exception:  # pragma: no cover
    pd = None

try:
    from docx import Document
except Exception:  # pragma: no cover
    Document = None


ROOT = Path(__file__).resolve().parent
WORKDIR = ROOT / "workspace"
UPLOADS = WORKDIR / "uploads"
OUTPUTS = WORKDIR / "outputs"
EDITOR_ASSETS = WORKDIR / "editor-assets"
for directory in (UPLOADS, OUTPUTS, EDITOR_ASSETS):
    directory.mkdir(parents=True, exist_ok=True)

app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = 250 * 1024 * 1024
CHAT_HISTORY: dict[str, list[dict[str, str]]] = {}
OCR_ENGINE = None


def tool_path(name: str) -> str | None:
    candidates = [name]
    if name == "soffice":
        candidates.extend([
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ])
    for candidate in candidates:
        found = shutil.which(candidate) if os.path.basename(candidate) == candidate else candidate
        if found and Path(found).exists():
            return str(found)
    return None


def save_upload(field: str = "files", many: bool = False) -> list[Path]:
    files = request.files.getlist(field)
    if not files or not files[0].filename:
        raise ValueError("Upload at least one file.")
    saved: list[Path] = []
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    for index, file in enumerate(files):
        filename = secure_filename(file.filename)
        target = UPLOADS / f"{stamp}-{index}-{filename}"
        file.save(target)
        saved.append(target)
    if not many and len(saved) != 1:
        raise ValueError("This tool accepts one file at a time.")
    return saved


def download_payload(path: Path, message: str):
    return jsonify({"message": message, "download_url": f"/download/{path.name}"})


def run_subprocess(command: list[str], cwd: Path | None = None):
    completed = subprocess.run(command, cwd=cwd, capture_output=True, text=True, timeout=180)
    if completed.returncode != 0:
        details = (completed.stderr or completed.stdout or "The conversion command failed.").strip()
        raise RuntimeError(details[-1200:])


def libreoffice_to_pdf(source: Path) -> Path:
    soffice = tool_path("soffice")
    if not soffice:
        raise RuntimeError("LibreOffice is required for Word, Excel, and PowerPoint conversion. Install it and restart the server.")
    run_subprocess([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(OUTPUTS), str(source)])
    result = OUTPUTS / f"{source.stem}.pdf"
    if not result.exists():
        matches = list(OUTPUTS.glob(f"{source.stem}*.pdf"))
        if not matches:
            raise RuntimeError("LibreOffice finished but no PDF was produced.")
        result = matches[0]
    return unique_output(result, ".pdf")


def unique_output(path: Path, suffix: str | None = None) -> Path:
    suffix = suffix or path.suffix
    target = OUTPUTS / f"{path.stem}-{datetime.now().strftime('%H%M%S%f')}{suffix}"
    if path.resolve() != target.resolve():
        shutil.move(str(path), target)
    return target


def notebook_to_pdf(source: Path) -> Path:
    run_subprocess([sys.executable, "-m", "nbconvert", "--to", "pdf", "--output-dir", str(OUTPUTS), str(source)])
    result = OUTPUTS / f"{source.stem}.pdf"
    if not result.exists():
        raise RuntimeError("Notebook conversion finished but no PDF was produced.")
    return unique_output(result, ".pdf")


def parse_pages(spec: str | None, total: int) -> list[int]:
    if not spec or spec.strip().lower() == "all":
        return list(range(total))
    pages: set[int] = set()
    for chunk in spec.split(","):
        part = chunk.strip()
        if not part:
            continue
        if "-" in part:
            start, end = [int(x) for x in part.split("-", 1)]
            pages.update(range(start - 1, end))
        else:
            pages.add(int(part) - 1)
    invalid = [p + 1 for p in pages if p < 0 or p >= total]
    if invalid:
        raise ValueError(f"Page numbers out of range: {invalid}")
    return sorted(pages)


def require_pdf_libs():
    if PdfReader is None or PdfWriter is None:
        raise RuntimeError("Install pypdf to use PDF tools.")


@app.get("/")
def index():
    return send_from_directory(ROOT, "index.html")


@app.get("/api/health")
def health():
    caps = {
        "backend": True,
        "LibreOffice": bool(tool_path("soffice")),
        "nbconvert": shutil.which("jupyter-nbconvert") is not None or _module_available("nbconvert"),
        "pypdf": PdfReader is not None and PdfWriter is not None,
        "PyMuPDF": fitz is not None,
        "pdf2docx": PdfToDocxConverter is not None,
        "Local LLM": local_llm_available(),
        "Local OCR": RapidOCR is not None,
        "Photoshop": bool(find_photoshop()),
    }
    missing = [name for name, available in caps.items() if not available and name not in {"Local LLM", "Photoshop"}]
    note = (
        "All core conversion engines are available. Local AI model support is optional."
        if not missing
        else f"Install missing optional engines to unlock every conversion path: {', '.join(missing)}."
    )
    return jsonify({
        "capabilities": caps,
        "note": note,
    })


def _module_available(name: str) -> bool:
    try:
        __import__(name)
        return True
    except Exception:
        return False


@app.post("/api/convert")
def convert():
    try:
        source = save_upload()[0]
        ext = source.suffix.lower()
        if ext in {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx"}:
            result = libreoffice_to_pdf(source)
        elif ext == ".ipynb":
            result = notebook_to_pdf(source)
        else:
            raise ValueError("Supported inputs: Word, Excel, PowerPoint, and .ipynb files.")
        return download_payload(result, f"Converted {source.name} to PDF.")
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/reverse")
def reverse():
    try:
        source = save_upload()[0]
        if source.suffix.lower() != ".pdf":
            raise ValueError("Upload a PDF for reverse conversion.")
        target = request.form.get("target", "docx")
        if target == "docx":
            if PdfToDocxConverter is None:
                raise RuntimeError("Install pdf2docx for PDF to Word conversion.")
            out = OUTPUTS / f"{source.stem}.docx"
            converter = PdfToDocxConverter(str(source))
            converter.convert(str(out))
            converter.close()
            result = unique_output(out, ".docx")
        elif target == "pptx":
            if fitz is None or Presentation is None:
                raise RuntimeError("Install pymupdf and python-pptx for PDF to PowerPoint conversion.")
            result = pdf_to_pptx(source)
        elif target == "xlsx":
            if fitz is None or pd is None:
                raise RuntimeError("Install pymupdf, pandas, and openpyxl for PDF to Excel text extraction.")
            result = pdf_to_xlsx(source)
        elif target == "ipynb":
            result = pdf_to_ipynb(source)
        elif target == "png":
            if fitz is None:
                raise RuntimeError("Install pymupdf for PDF to image conversion.")
            result = pdf_to_images_zip(source)
        else:
            raise ValueError("Unsupported reverse target.")
        return download_payload(result, f"Created {target.upper()} output from {source.name}.")
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


def pdf_to_pptx(source: Path) -> Path:
    doc = fitz.open(source)
    deck = Presentation()
    deck.slide_width = Inches(13.333)
    deck.slide_height = Inches(7.5)
    blank = deck.slide_layouts[6]
    temp_dir = Path(tempfile.mkdtemp(dir=WORKDIR))
    for page_index, page in enumerate(doc):
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
        image_path = temp_dir / f"page-{page_index + 1}.png"
        pix.save(image_path)
        slide = deck.slides.add_slide(blank)
        slide.shapes.add_picture(str(image_path), 0, 0, width=deck.slide_width, height=deck.slide_height)
    out = OUTPUTS / f"{source.stem}.pptx"
    deck.save(out)
    shutil.rmtree(temp_dir, ignore_errors=True)
    return unique_output(out, ".pptx")


def pdf_to_xlsx(source: Path) -> Path:
    doc = fitz.open(source)
    rows = [{"page": i + 1, "text": page.get_text("text")} for i, page in enumerate(doc)]
    out = OUTPUTS / f"{source.stem}.xlsx"
    pd.DataFrame(rows).to_excel(out, index=False)
    return unique_output(out, ".xlsx")


def pdf_to_ipynb(source: Path) -> Path:
    require_pdf_libs()
    reader = PdfReader(str(source))
    cells = []
    for index, page in enumerate(reader.pages):
        text = page.extract_text() or ""
        cells.append({"cell_type": "markdown", "metadata": {}, "source": [f"## Page {index + 1}\n\n", text]})
    notebook = {"cells": cells, "metadata": {}, "nbformat": 4, "nbformat_minor": 5}
    out = OUTPUTS / f"{source.stem}.ipynb"
    out.write_text(json.dumps(notebook, indent=2), encoding="utf-8")
    return unique_output(out, ".ipynb")


def pdf_to_images_zip(source: Path) -> Path:
    doc = fitz.open(source)
    out = OUTPUTS / f"{source.stem}-pages.zip"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
        for page_index, page in enumerate(doc):
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
            image_path = OUTPUTS / f"{source.stem}-page-{page_index + 1}.png"
            pix.save(image_path)
            archive.write(image_path, image_path.name)
            image_path.unlink(missing_ok=True)
    return unique_output(out, ".zip")


@app.post("/api/pdf/merge")
def merge_pdf():
    try:
        require_pdf_libs()
        sources = save_upload(many=True)
        if len(sources) < 2:
            raise ValueError("Choose at least two PDFs to merge.")
        writer = PdfWriter()
        for source in sources:
            reader = PdfReader(str(source))
            for page in reader.pages:
                writer.add_page(page)
        out = OUTPUTS / f"merged-{datetime.now().strftime('%H%M%S%f')}.pdf"
        with out.open("wb") as handle:
            writer.write(handle)
        return download_payload(out, f"Merged {len(sources)} PDFs.")
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/pdf/split")
def split_pdf():
    try:
        require_pdf_libs()
        source = save_upload()[0]
        reader = PdfReader(str(source))
        mode = request.form.get("mode", "ranges")
        out = OUTPUTS / f"{source.stem}-split-{datetime.now().strftime('%H%M%S%f')}.zip"
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
            if mode == "single":
                groups = [[i] for i in range(len(reader.pages))]
            else:
                groups = [parse_pages(request.form.get("ranges"), len(reader.pages))]
            for group_index, pages in enumerate(groups, start=1):
                writer = PdfWriter()
                for page_number in pages:
                    writer.add_page(reader.pages[page_number])
                temp_pdf = OUTPUTS / f"{source.stem}-part-{group_index}.pdf"
                with temp_pdf.open("wb") as handle:
                    writer.write(handle)
                archive.write(temp_pdf, temp_pdf.name)
                temp_pdf.unlink(missing_ok=True)
        return download_payload(out, "Split PDF into a ZIP archive.")
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/pdf/edit")
def edit_pdf():
    try:
        require_pdf_libs()
        source = save_upload()[0]
        operation = request.form.get("operation", "rotate")
        if operation in {
            "add_text", "add_image", "redact_area", "redact_text", "highlight", "whiteout",
            "underline_text", "strike_text", "sticky_note", "shape", "signature",
            "compress", "delete_pages", "extract_pages", "duplicate_pages", "rearrange_pages",
            "insert_blank_page", "replace_text", "stamp", "page_numbers", "crop_pages",
            "remove_annotations", "flatten_page",
        }:
            if fitz is None:
                raise RuntimeError("Install pymupdf for advanced PDF editing.")
            result = advanced_pdf_edit(source, operation)
            return download_payload(result, f"Applied {operation.replace('_', ' ')} edit.")
        reader = PdfReader(str(source))
        writer = PdfWriter()
        pages = parse_pages(request.form.get("pages"), len(reader.pages))
        if operation == "rotate":
            rotation = int(request.form.get("rotation", "90"))
            for index, page in enumerate(reader.pages):
                if index in pages:
                    page.rotate(rotation)
                writer.add_page(page)
        elif operation == "encrypt":
            for page in reader.pages:
                writer.add_page(page)
            password = request.form.get("value") or "password"
            writer.encrypt(password)
        elif operation == "watermark":
            if canvas is None:
                raise RuntimeError("Install reportlab to add text watermarks.")
            watermark = build_watermark(request.form.get("value") or "Confidential")
            mark_reader = PdfReader(str(watermark))
            mark_page = mark_reader.pages[0]
            for index, page in enumerate(reader.pages):
                if index in pages:
                    page.merge_page(mark_page)
                writer.add_page(page)
        else:
            raise ValueError("Unsupported edit operation.")
        out = OUTPUTS / f"{source.stem}-{operation}-{datetime.now().strftime('%H%M%S%f')}.pdf"
        with out.open("wb") as handle:
            writer.write(handle)
        return download_payload(out, f"Applied {operation} edit.")
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/pdf/tools")
def pdf_tools():
    try:
        if fitz is None:
            raise RuntimeError("Install pymupdf for advanced PDF tools.")
        source = save_upload()[0]
        if source.suffix.lower() != ".pdf":
            raise ValueError("Upload a PDF for this tool.")
        operation = request.form.get("operation", "extract_text")
        if operation == "extract_text":
            result = extract_pdf_text(source)
        elif operation == "extract_images":
            result = extract_pdf_images(source)
        elif operation == "grayscale":
            result = grayscale_pdf(source)
        elif operation == "remove_blank_pages":
            result = remove_blank_pages(source)
        elif operation == "repair_optimize":
            result = repair_optimize_pdf(source)
        elif operation == "metadata_report":
            result = metadata_report(source)
        elif operation == "set_metadata":
            result = set_pdf_metadata(source)
        else:
            raise ValueError("Unsupported PDF tool.")
        return download_payload(result, f"Applied {operation.replace('_', ' ')} tool.")
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


def extract_pdf_text(source: Path) -> Path:
    doc = fitz.open(source)
    lines = []
    for index, page in enumerate(doc, start=1):
        lines.append(f"--- Page {index} ---")
        lines.append(page.get_text("text").strip())
        lines.append("")
    doc.close()
    out = OUTPUTS / f"{source.stem}-text-{datetime.now().strftime('%H%M%S%f')}.txt"
    out.write_text("\n".join(lines), encoding="utf-8")
    return out


def extract_pdf_images(source: Path) -> Path:
    doc = fitz.open(source)
    out = OUTPUTS / f"{source.stem}-images-{datetime.now().strftime('%H%M%S%f')}.zip"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
        count = 0
        for page_index, page in enumerate(doc, start=1):
            for image_index, image in enumerate(page.get_images(full=True), start=1):
                xref = image[0]
                data = doc.extract_image(xref)
                ext = data.get("ext", "png")
                count += 1
                archive.writestr(f"page-{page_index}-image-{image_index}.{ext}", data["image"])
        if count == 0:
            archive.writestr("no-images.txt", "No embedded images were found in this PDF.")
    doc.close()
    return out


def grayscale_pdf(source: Path) -> Path:
    doc = fitz.open(source)
    out_doc = fitz.open()
    for page in doc:
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), colorspace=fitz.csGRAY, alpha=False, annots=True)
        new_page = out_doc.new_page(width=page.rect.width, height=page.rect.height)
        new_page.insert_image(new_page.rect, stream=pix.tobytes("png"))
    doc.close()
    out = OUTPUTS / f"{source.stem}-grayscale-{datetime.now().strftime('%H%M%S%f')}.pdf"
    out_doc.save(out, garbage=4, deflate=True)
    out_doc.close()
    return out


def remove_blank_pages(source: Path) -> Path:
    doc = fitz.open(source)
    kept = fitz.open()
    removed = 0
    for index, page in enumerate(doc):
        text = page.get_text("text").strip()
        image_count = len(page.get_images(full=True))
        drawings = len(page.get_drawings())
        if text or image_count or drawings:
            kept.insert_pdf(doc, from_page=index, to_page=index)
        else:
            removed += 1
    if len(kept) == 0:
        doc.close()
        kept.close()
        raise ValueError("All pages appear blank, so no output was created.")
    out = OUTPUTS / f"{source.stem}-no-blank-pages-{datetime.now().strftime('%H%M%S%f')}.pdf"
    kept.save(out, garbage=4, deflate=True)
    doc.close()
    kept.close()
    return out


def repair_optimize_pdf(source: Path) -> Path:
    doc = fitz.open(source)
    out = OUTPUTS / f"{source.stem}-optimized-{datetime.now().strftime('%H%M%S%f')}.pdf"
    doc.save(out, garbage=4, deflate=True, clean=True)
    doc.close()
    return out


def metadata_report(source: Path) -> Path:
    doc = fitz.open(source)
    report = {
        "file": source.name,
        "pages": len(doc),
        "metadata": doc.metadata,
        "is_encrypted": doc.is_encrypted,
        "page_sizes": [
            {"page": index + 1, "width": page.rect.width, "height": page.rect.height}
            for index, page in enumerate(doc)
        ],
    }
    doc.close()
    out = OUTPUTS / f"{source.stem}-metadata-{datetime.now().strftime('%H%M%S%f')}.json"
    out.write_text(json.dumps(report, indent=2), encoding="utf-8")
    return out


def set_pdf_metadata(source: Path) -> Path:
    doc = fitz.open(source)
    metadata = dict(doc.metadata or {})
    for key in ["title", "author", "subject", "keywords", "creator", "producer"]:
        value = request.form.get(key)
        if value is not None and value.strip():
            metadata[key] = value.strip()
    doc.set_metadata(metadata)
    out = OUTPUTS / f"{source.stem}-metadata-updated-{datetime.now().strftime('%H%M%S%f')}.pdf"
    doc.save(out, garbage=4, deflate=True)
    doc.close()
    return out


def find_photoshop() -> str | None:
    configured = os.environ.get("PHOTOSHOP_PATH")
    candidates: list[Path] = []
    if configured:
        candidates.append(Path(configured))
    for root in (Path(r"C:\Program Files\Adobe"), Path(r"C:\Program Files (x86)\Adobe")):
        if root.exists():
            candidates.extend(root.glob("Adobe Photoshop */Photoshop.exe"))
            candidates.extend(root.glob("Photoshop*/Photoshop.exe"))
    try:
        import winreg

        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Photoshop.exe") as key:
                    candidates.append(Path(winreg.QueryValue(key, None)))
            except OSError:
                pass
    except Exception:
        pass
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    return None


def editor_document_path(document_id: str) -> Path:
    if not re.fullmatch(r"[a-f0-9]{32}", document_id or ""):
        raise ValueError("Invalid editor document id.")
    path = UPLOADS / f"editor-{document_id}.pdf"
    if not path.exists():
        raise FileNotFoundError("This editing session expired. Open the PDF again.")
    return path


def pdf_color_hex(value: int | None) -> str:
    try:
        return f"#{int(value or 0) & 0xFFFFFF:06x}"
    except Exception:
        return "#17212b"


def normalized_font(font_name: str | None) -> tuple[str, str]:
    value = (font_name or "Helvetica").lower()
    if "cour" in value:
        return "Courier New", "cour"
    if "times" in value or "serif" in value:
        if "bold" in value:
            return "Times New Roman", "tibo"
        if "italic" in value or "oblique" in value:
            return "Times New Roman", "tiit"
        return "Times New Roman", "tiro"
    if "bold" in value:
        return "Arial", "hebo"
    if "italic" in value or "oblique" in value:
        return "Arial", "heit"
    return "Arial", "helv"


def editor_text_blocks(page) -> list[dict]:
    blocks: list[dict] = []
    for block_index, block in enumerate(page.get_text("dict").get("blocks", [])):
        if block.get("type") != 0:
            continue
        lines = block.get("lines", [])
        spans = [span for line in lines for span in line.get("spans", []) if span.get("text")]
        text = "\n".join(
            "".join(span.get("text", "") for span in line.get("spans", [])).rstrip()
            for line in lines
        ).strip()
        if not text or not spans:
            continue
        primary = max(spans, key=lambda span: len(span.get("text", "")))
        family, pdf_font = normalized_font(primary.get("font"))
        blocks.append({
            "id": f"text-{block_index}",
            "type": "text",
            "bbox": [round(float(value), 2) for value in block.get("bbox", primary.get("bbox"))],
            "text": text,
            "fontFamily": family,
            "pdfFont": pdf_font,
            "sourceFont": primary.get("font", "Helvetica"),
            "fontSize": round(float(primary.get("size", 12)), 1),
            "color": pdf_color_hex(primary.get("color")),
            "align": "left",
            "replaceOriginal": True,
        })
    return blocks


def editor_image_blocks(doc, page, document_id: str, page_number: int) -> list[dict]:
    images: list[dict] = []
    for image_index, info in enumerate(page.get_image_info(xrefs=True)):
        xref = int(info.get("xref") or 0)
        bbox = info.get("bbox")
        if not xref or not bbox:
            continue
        try:
            extracted = doc.extract_image(xref)
        except Exception:
            continue
        extension = extracted.get("ext", "png")
        filename = f"editor-{document_id}-p{page_number}-image-{image_index}.{extension}"
        target = EDITOR_ASSETS / filename
        if not target.exists():
            target.write_bytes(extracted["image"])
        images.append({
            "id": f"image-{page_number}-{image_index}",
            "type": "image",
            "xref": xref,
            "bbox": [round(float(value), 2) for value in bbox],
            "url": f"/editor-assets/{filename}",
            "rotation": 0,
            "crop": [0, 0, 0, 0],
            "replaceOriginal": True,
        })
    return images


def editor_link_blocks(page) -> list[dict]:
    links: list[dict] = []
    for index, link in enumerate(page.get_links()):
        rect = link.get("from")
        if not rect:
            continue
        links.append({
            "id": f"link-{index}",
            "type": "link",
            "bbox": [round(float(value), 2) for value in rect],
            "url": link.get("uri") or "",
            "targetPage": int(link.get("page", -1)) + 1 if link.get("page", -1) >= 0 else None,
            "label": "Link",
        })
    return links


def editor_page_payload(document_id: str, page_number: int) -> dict:
    source = editor_document_path(document_id)
    doc = fitz.open(source)
    if page_number < 1 or page_number > len(doc):
        doc.close()
        raise ValueError("Page number is out of range.")
    page = doc[page_number - 1]
    matrix = fitz.Matrix(1.6, 1.6)
    pix = page.get_pixmap(matrix=matrix, alpha=False, annots=True)
    preview_name = f"editor-{document_id}-page-{page_number}.png"
    preview_path = OUTPUTS / preview_name
    pix.save(preview_path)
    payload = {
        "documentId": document_id,
        "page": page_number,
        "pageCount": len(doc),
        "width": round(float(page.rect.width), 2),
        "height": round(float(page.rect.height), 2),
        "previewUrl": f"/preview/{preview_name}?v={int(preview_path.stat().st_mtime_ns)}",
        "textBlocks": editor_text_blocks(page),
        "imageBlocks": editor_image_blocks(doc, page, document_id, page_number),
        "links": editor_link_blocks(page),
    }
    doc.close()
    return payload


@app.post("/api/editor/open")
def editor_open():
    try:
        if fitz is None:
            raise RuntimeError("Install pymupdf to use the Acrobat-style editor.")
        uploaded = request.files.get("file") or request.files.get("files")
        if uploaded is None or not uploaded.filename:
            raise ValueError("Choose a PDF to edit.")
        document_id = uuid.uuid4().hex
        target = UPLOADS / f"editor-{document_id}.pdf"
        uploaded.save(target)
        doc = fitz.open(target)
        if not doc.is_pdf or len(doc) == 0:
            doc.close()
            target.unlink(missing_ok=True)
            raise ValueError("The selected file is not a readable PDF.")
        page_count = len(doc)
        title = doc.metadata.get("title") or Path(uploaded.filename).stem
        doc.close()
        payload = editor_page_payload(document_id, 1)
        payload.update({
            "title": title,
            "filename": secure_filename(uploaded.filename),
            "pageOrder": [{"source": index} for index in range(1, page_count + 1)],
            "capabilities": {
                "ocr": RapidOCR is not None,
                "photoshop": bool(find_photoshop()),
                "spellcheck": True,
                "richMedia": True,
            },
        })
        return jsonify(payload)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.get("/api/editor/page/<document_id>/<int:page_number>")
def editor_page(document_id: str, page_number: int):
    try:
        return jsonify(editor_page_payload(document_id, page_number))
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


def get_ocr_engine():
    global OCR_ENGINE
    if RapidOCR is None:
        raise RuntimeError("Local OCR is unavailable. Install rapidocr-onnxruntime.")
    if OCR_ENGINE is None:
        OCR_ENGINE = RapidOCR()
    return OCR_ENGINE


@app.post("/api/editor/ocr")
def editor_ocr():
    try:
        data = request.get_json(force=True)
        source = editor_document_path(data.get("documentId", ""))
        page_number = int(data.get("page", 1))
        doc = fitz.open(source)
        page = doc[page_number - 1]
        native_blocks = editor_text_blocks(page)
        if not native_blocks:
            for candidate in doc:
                native_blocks = editor_text_blocks(candidate)
                if native_blocks:
                    break
        family = native_blocks[0]["fontFamily"] if native_blocks else "Arial"
        pdf_font = native_blocks[0]["pdfFont"] if native_blocks else "helv"
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
        image = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
        result, _ = get_ocr_engine()(image)
        blocks = []
        for index, item in enumerate(result or []):
            points, text, score = item[0], str(item[1]), float(item[2])
            xs = [float(point[0]) / 2 for point in points]
            ys = [float(point[1]) / 2 for point in points]
            bbox = [min(xs), min(ys), max(xs), max(ys)]
            height = max(6.0, bbox[3] - bbox[1])
            blocks.append({
                "id": f"ocr-{page_number}-{index}",
                "type": "text",
                "bbox": [round(value, 2) for value in bbox],
                "text": text,
                "fontFamily": family,
                "pdfFont": pdf_font,
                "fontSize": round(max(7.0, min(48.0, height * 0.78)), 1),
                "color": "#111111",
                "align": "left",
                "replaceOriginal": True,
                "ocr": True,
                "confidence": round(score, 3),
            })
        doc.close()
        return jsonify({"blocks": blocks, "count": len(blocks), "fontMatch": family})
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/editor/asset")
def editor_asset():
    try:
        uploaded = request.files.get("file")
        if uploaded is None or not uploaded.filename:
            raise ValueError("Choose an image, video, or audio file.")
        asset_id = uuid.uuid4().hex
        filename = secure_filename(uploaded.filename) or "asset.bin"
        suffix = Path(filename).suffix.lower()
        target = EDITOR_ASSETS / f"asset-{asset_id}{suffix}"
        uploaded.save(target)
        return jsonify({
            "assetId": asset_id,
            "filename": filename,
            "url": f"/editor-assets/{target.name}",
            "kind": request.form.get("kind") or "asset",
        })
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


def editor_asset_path(asset_id: str) -> Path:
    if not re.fullmatch(r"[a-f0-9]{32}", asset_id or ""):
        raise ValueError("Invalid editor asset id.")
    matches = list(EDITOR_ASSETS.glob(f"asset-{asset_id}.*"))
    if not matches:
        raise FileNotFoundError("The editor asset could not be found.")
    return matches[0]


@app.post("/api/editor/photoshop")
def editor_photoshop():
    try:
        data = request.get_json(force=True)
        photoshop = find_photoshop()
        if not photoshop:
            raise RuntimeError("Adobe Photoshop is not installed. Install Photoshop or set PHOTOSHOP_PATH to Photoshop.exe.")
        source = editor_document_path(data.get("documentId", ""))
        page_number = int(data.get("page", 1))
        xref = int(data.get("xref", 0))
        doc = fitz.open(source)
        extracted = doc.extract_image(xref)
        doc.close()
        asset_id = uuid.uuid4().hex
        target = EDITOR_ASSETS / f"asset-{asset_id}.{extracted.get('ext', 'png')}"
        target.write_bytes(extracted["image"])
        subprocess.Popen([photoshop, str(target)], cwd=str(target.parent))
        return jsonify({
            "assetId": asset_id,
            "filename": target.name,
            "url": f"/editor-assets/{target.name}",
            "message": "Opened the image in Photoshop. Save it there, then export this PDF to use the saved version.",
        })
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.get("/editor-assets/<path:filename>")
def editor_asset_file(filename: str):
    return send_from_directory(EDITOR_ASSETS, filename, as_attachment=False)


def payload_rect(values, page_rect) -> "fitz.Rect":
    if not isinstance(values, (list, tuple)) or len(values) != 4:
        raise ValueError("An editor object has an invalid bounding box.")
    x0, y0, x1, y1 = [float(value) for value in values]
    rect = fitz.Rect(
        max(0, min(page_rect.width, x0)),
        max(0, min(page_rect.height, y0)),
        max(0, min(page_rect.width, x1)),
        max(0, min(page_rect.height, y1)),
    )
    if rect.width < 1 or rect.height < 1:
        raise ValueError("An editor object is too small to export.")
    return rect


def insert_reflow_text(page, rect, text: str, font: str, size: float, color, align: str = "left"):
    font = normalized_font(font)[1] if font not in {"helv", "hebo", "heit", "cour", "tiro", "tibo", "tiit"} else font
    trial = max(6.0, min(96.0, float(size or 12)))
    while trial >= 6:
        remaining = page.insert_textbox(
            rect,
            text,
            fontsize=trial,
            fontname=font,
            color=color,
            align=align_value(align),
            overlay=True,
        )
        if remaining >= 0:
            return trial
        trial -= 0.5
    expanded = fitz.Rect(rect.x0, rect.y0, rect.x1, page.rect.height - 6)
    page.insert_textbox(expanded, text, fontsize=6, fontname=font, color=color, align=align_value(align), overlay=True)
    return 6.0


def prepared_editor_image(doc, edit: dict) -> bytes:
    asset_id = edit.get("assetId")
    if asset_id:
        data = editor_asset_path(asset_id).read_bytes()
    else:
        xref = int(edit.get("xref") or 0)
        if not xref:
            raise ValueError("An image edit is missing its source image.")
        data = doc.extract_image(xref)["image"]
    if Image is None:
        return data
    image = Image.open(io.BytesIO(data))
    image = ImageOps.exif_transpose(image).convert("RGBA")
    crop = edit.get("crop") or [0, 0, 0, 0]
    if len(crop) == 4:
        left, top, right, bottom = [max(0.0, min(95.0, float(value))) / 100 for value in crop]
        box = (
            int(image.width * left),
            int(image.height * top),
            max(int(image.width * left) + 1, int(image.width * (1 - right))),
            max(int(image.height * top) + 1, int(image.height * (1 - bottom))),
        )
        image = image.crop(box)
    rotation = float(edit.get("rotation") or 0)
    if rotation:
        image = image.rotate(-rotation, expand=True, resample=Image.Resampling.BICUBIC)
    output = io.BytesIO()
    image.save(output, format="PNG")
    return output.getvalue()


def apply_editor_content(doc, payload: dict):
    text_edits = payload.get("textEdits") or []
    image_edits = payload.get("imageEdits") or []
    for page_index in range(len(doc)):
        page_number = page_index + 1
        page = doc[page_index]
        page_text = [edit for edit in text_edits if int(edit.get("page", 0)) == page_number]
        page_images = [edit for edit in image_edits if int(edit.get("page", 0)) == page_number]
        prepared_images: list[tuple[dict, bytes]] = []
        for edit in page_images:
            if not edit.get("deleted"):
                prepared_images.append((edit, prepared_editor_image(doc, edit)))
        has_redactions = False
        for edit in page_text:
            if edit.get("replaceOriginal"):
                page.add_redact_annot(payload_rect(edit.get("sourceBbox") or edit.get("bbox"), page.rect), fill=(1, 1, 1))
                has_redactions = True
        for edit in page_images:
            if edit.get("replaceOriginal"):
                page.add_redact_annot(payload_rect(edit.get("sourceBbox") or edit.get("bbox"), page.rect), fill=(1, 1, 1))
                has_redactions = True
        if has_redactions:
            page.apply_redactions()
        for edit in page_text:
            text = str(edit.get("text") or "")
            if not text.strip():
                continue
            insert_reflow_text(
                page,
                payload_rect(edit.get("bbox"), page.rect),
                text,
                str(edit.get("pdfFont") or edit.get("fontFamily") or "helv"),
                float(edit.get("fontSize") or 12),
                hex_to_rgb(str(edit.get("color") or "#17212b")),
                str(edit.get("align") or "left"),
            )
        for edit, image_data in prepared_images:
            page.insert_image(payload_rect(edit.get("bbox"), page.rect), stream=image_data, keep_proportion=False, overlay=True)


def build_editor_document(source: Path, payload: dict):
    source_doc = fitz.open(source)
    apply_editor_content(source_doc, payload)
    page_entries = payload.get("pages") or [{"source": index + 1} for index in range(len(source_doc))]
    output_doc = fitz.open()
    source_to_output: dict[int, list[int]] = {}
    for entry in page_entries:
        if entry.get("blank"):
            width = float(entry.get("width") or (source_doc[0].rect.width if len(source_doc) else 612))
            height = float(entry.get("height") or (source_doc[0].rect.height if len(source_doc) else 792))
            output_doc.new_page(width=width, height=height)
            continue
        source_number = int(entry.get("source") or 0)
        if source_number < 1 or source_number > len(source_doc):
            raise ValueError("Page order contains an invalid page.")
        source_page = source_doc[source_number - 1]
        crop = entry.get("crop")
        if crop:
            source_page.set_cropbox(payload_rect(crop, source_page.rect))
        output_index = len(output_doc)
        output_doc.insert_pdf(source_doc, from_page=source_number - 1, to_page=source_number - 1, links=True, annots=True)
        source_to_output.setdefault(source_number, []).append(output_index)
    source_doc.close()
    return output_doc, source_to_output


def apply_editor_interactions(doc, source_to_output: dict[int, list[int]], payload: dict):
    for item in payload.get("interactions") or []:
        source_page = int(item.get("page") or 0)
        for output_index in source_to_output.get(source_page, []):
            page = doc[output_index]
            rect = payload_rect(item.get("bbox"), page.rect)
            kind = item.get("kind", "link")
            label = str(item.get("label") or ("Open link" if kind in {"link", "button"} else "Media attachment"))[:100]
            if kind in {"link", "button"}:
                page.draw_rect(rect, color=(0.14, 0.32, 0.64), fill=(0.93, 0.96, 1), overlay=True)
                insert_reflow_text(page, rect + (4, 3, -4, -3), label, "hebo", 10, (0.1, 0.25, 0.58), "center")
                target_page = item.get("targetPage")
                if target_page:
                    destinations = source_to_output.get(int(target_page), [])
                    if destinations:
                        page.insert_link({"kind": fitz.LINK_GOTO, "from": rect, "page": destinations[0]})
                elif item.get("url"):
                    page.insert_link({"kind": fitz.LINK_URI, "from": rect, "uri": str(item["url"])})
            elif kind in {"video", "audio"}:
                asset = editor_asset_path(str(item.get("assetId") or ""))
                page.draw_rect(rect, color=(0.45, 0.12, 0.1), fill=(1, 0.95, 0.94), overlay=True)
                insert_reflow_text(page, rect + (4, 3, -4, -3), label, "hebo", 10, (0.45, 0.08, 0.06), "center")
                page.add_file_annot(rect.tl, asset.read_bytes(), asset.name, ufilename=asset.name, desc=label)


def apply_editor_layout(doc, layout: dict):
    header = str(layout.get("header") or "").strip()
    footer = str(layout.get("footer") or "").strip()
    watermark = str(layout.get("watermark") or "").strip()
    add_numbers = bool(layout.get("pageNumbers"))
    for index, page in enumerate(doc):
        color = (0.22, 0.24, 0.28)
        if header:
            insert_reflow_text(page, fitz.Rect(32, 14, page.rect.width - 32, 34), header, "helv", 9, color, "center")
        footer_text = footer
        if add_numbers:
            number_text = f"Page {index + 1} of {len(doc)}"
            footer_text = f"{footer_text} - {number_text}" if footer_text else number_text
        if footer_text:
            insert_reflow_text(page, fitz.Rect(32, page.rect.height - 30, page.rect.width - 32, page.rect.height - 10), footer_text, "helv", 9, color, "center")
        if watermark:
            box = fitz.Rect(page.rect.width * 0.12, page.rect.height * 0.45, page.rect.width * 0.88, page.rect.height * 0.57)
            page.insert_textbox(box, watermark[:120], fontsize=34, fontname="hebo", color=(0.82, 0.82, 0.82), align=1, overlay=True)


def save_split_document(doc, stem: str) -> Path:
    archive_path = OUTPUTS / f"{stem}-split-{datetime.now().strftime('%H%M%S%f')}.zip"
    with zipfile.ZipFile(archive_path, "w", zipfile.ZIP_DEFLATED) as archive:
        for index in range(len(doc)):
            part = fitz.open()
            part.insert_pdf(doc, from_page=index, to_page=index, links=True, annots=True)
            data = part.tobytes(garbage=4, deflate=True)
            part.close()
            archive.writestr(f"{stem}-page-{index + 1}.pdf", data)
    return archive_path


@app.post("/api/editor/export")
def editor_export():
    try:
        if fitz is None:
            raise RuntimeError("Install pymupdf to export edited PDFs.")
        payload = request.get_json(force=True)
        source = editor_document_path(payload.get("documentId", ""))
        doc, source_to_output = build_editor_document(source, payload)
        if len(doc) == 0:
            doc.close()
            raise ValueError("The document must contain at least one page.")
        apply_editor_interactions(doc, source_to_output, payload)
        apply_editor_layout(doc, payload.get("layout") or {})
        if payload.get("split"):
            result = save_split_document(doc, source.stem)
            doc.close()
            return download_payload(result, "Exported every edited page as a separate PDF in a ZIP archive.")
        output = OUTPUTS / f"{source.stem}-acrobat-edit-{datetime.now().strftime('%H%M%S%f')}.pdf"
        doc.save(output, garbage=4, deflate=True, clean=True)
        doc.close()
        return download_payload(output, "Exported the edited, searchable PDF.")
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/pdf/preview")
def preview_pdf():
    try:
        if fitz is None:
            raise RuntimeError("Install pymupdf for PDF previews.")
        source = save_upload()[0]
        if source.suffix.lower() != ".pdf":
            raise ValueError("Upload a PDF to preview.")
        page_number = int(request.form.get("page", "1"))
        doc = fitz.open(source)
        if page_number < 1 or page_number > len(doc):
            raise ValueError(f"Page must be between 1 and {len(doc)}.")
        page = doc[page_number - 1]
        pix = page.get_pixmap(matrix=fitz.Matrix(1.4, 1.4), alpha=False)
        out = OUTPUTS / f"{source.stem}-page-{page_number}-{datetime.now().strftime('%H%M%S%f')}.png"
        pix.save(out)
        payload = {
            "download_url": f"/download/{out.name}",
            "page_count": len(doc),
            "page": page_number,
            "width": page.rect.width,
            "height": page.rect.height,
            "message": f"Previewed page {page_number} of {len(doc)}.",
        }
        doc.close()
        return jsonify(payload)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


def advanced_pdf_edit(source: Path, operation: str) -> Path:
    doc = fitz.open(source)
    pages = parse_pages(request.form.get("pages"), len(doc))
    text = request.form.get("value") or ""
    color = hex_to_rgb(request.form.get("color") or "#17212b")
    fill = hex_to_rgb(request.form.get("fill") or "#ffffff")
    opacity = clamp_float(request.form.get("opacity"), 0.05, 1.0, 1.0)
    fontsize = clamp_float(request.form.get("font_size"), 6, 96, 12)
    fontname = request.form.get("font", "helv")
    rect = form_rect()

    if operation in {"compress", "delete_pages", "extract_pages", "duplicate_pages", "rearrange_pages", "insert_blank_page", "remove_annotations", "flatten_page"}:
        return organize_or_compress_pdf(doc, source, operation, pages)

    for page_index in pages:
        page = doc[page_index]
        target_rect = scale_rect_to_page(rect, page.rect)
        if operation == "add_text":
            if not text.strip():
                raise ValueError("Enter text to add to the PDF.")
            page.insert_textbox(
                target_rect,
                text,
                fontsize=fontsize,
                fontname=fontname,
                color=color,
                fill=fill if request.form.get("fill_box") == "on" else None,
                align=align_value(request.form.get("align")),
                overlay=True,
            )
        elif operation == "add_image":
            image = request.files.get("image")
            if image is None or not image.filename:
                raise ValueError("Choose an image to add.")
            image_bytes = image.read()
            page.insert_image(target_rect, stream=image_bytes, overlay=True, keep_proportion=True)
        elif operation == "signature":
            image = request.files.get("image")
            if image is not None and image.filename:
                page.insert_image(target_rect, stream=image.read(), overlay=True, keep_proportion=True)
            elif text.strip():
                page.insert_textbox(
                    target_rect,
                    text,
                    fontsize=fontsize,
                    fontname="heit",
                    color=color,
                    align=1,
                    overlay=True,
                )
            else:
                raise ValueError("Add signature text or choose a signature image.")
        elif operation == "redact_area":
            page.add_redact_annot(target_rect, fill=fill)
            page.apply_redactions()
        elif operation == "redact_text":
            if not text.strip():
                raise ValueError("Enter the exact text to find and remove.")
            matches = page.search_for(text)
            for match in matches:
                page.add_redact_annot(match, fill=fill)
            if matches:
                page.apply_redactions()
        elif operation == "replace_text":
            search = request.form.get("search") or text
            replacement = request.form.get("replacement") or request.form.get("new_text") or ""
            if not search.strip():
                raise ValueError("Enter exact text to replace.")
            if not replacement.strip():
                raise ValueError("Enter replacement text.")
            matches = page.search_for(search)
            for match in matches:
                page.add_redact_annot(match, fill=fill)
            if matches:
                page.apply_redactions()
                for match in matches:
                    page.insert_textbox(
                        match + (-1, -1, 1, 1),
                        replacement,
                        fontsize=fontsize,
                        fontname=fontname,
                        color=color,
                        align=align_value(request.form.get("align")),
                        overlay=True,
                    )
        elif operation == "whiteout":
            page.draw_rect(target_rect, color=fill, fill=fill, overlay=True)
        elif operation == "highlight":
            annot = page.add_highlight_annot(target_rect)
            annot.set_colors(stroke=color)
            annot.set_opacity(opacity)
            annot.update()
        elif operation == "underline_text":
            add_text_markup(page, text, color, "underline")
        elif operation == "strike_text":
            add_text_markup(page, text, color, "strike")
        elif operation == "sticky_note":
            note = page.add_text_annot(target_rect.tl, text or "Note")
            note.set_info(title="ForgeConvert", content=text or "Note")
            note.update()
        elif operation == "stamp":
            stamp_text = text.strip() or "APPROVED"
            page.draw_rect(target_rect, color=color, fill=fill, fill_opacity=opacity, overlay=True)
            page.insert_textbox(
                target_rect,
                stamp_text[:80],
                fontsize=fontsize,
                fontname="hebo",
                color=color,
                align=1,
                overlay=True,
            )
        elif operation == "page_numbers":
            label = request.form.get("prefix") or "Page"
            footer = fitz.Rect(page.rect.width * 0.36, page.rect.height - 42, page.rect.width * 0.64, page.rect.height - 18)
            page.insert_textbox(
                footer,
                f"{label} {page_index + 1} of {len(doc)}",
                fontsize=fontsize,
                fontname=fontname,
                color=color,
                align=1,
                overlay=True,
            )
        elif operation == "crop_pages":
            page.set_cropbox(target_rect)
        elif operation == "shape":
            shape = request.form.get("shape", "rectangle")
            if shape == "ellipse":
                page.draw_oval(target_rect, color=color, fill=fill, fill_opacity=opacity, overlay=True)
            elif shape == "line":
                page.draw_line(target_rect.tl, target_rect.br, color=color, width=2, overlay=True)
            else:
                page.draw_rect(target_rect, color=color, fill=fill, fill_opacity=opacity, overlay=True)
    out = OUTPUTS / f"{source.stem}-{operation}-{datetime.now().strftime('%H%M%S%f')}.pdf"
    doc.save(out, garbage=4, deflate=True)
    doc.close()
    return out


def organize_or_compress_pdf(doc, source: Path, operation: str, pages: list[int]) -> Path:
    if operation == "compress":
        out = OUTPUTS / f"{source.stem}-compressed-{datetime.now().strftime('%H%M%S%f')}.pdf"
        doc.save(out, garbage=4, deflate=True, clean=True)
        doc.close()
        return out
    if operation == "delete_pages":
        if len(pages) >= len(doc):
            raise ValueError("A PDF must keep at least one page.")
        doc.delete_pages(pages)
    elif operation == "extract_pages":
        extracted = fitz.open()
        for page_index in pages:
            extracted.insert_pdf(doc, from_page=page_index, to_page=page_index)
        doc.close()
        out = OUTPUTS / f"{source.stem}-extracted-{datetime.now().strftime('%H%M%S%f')}.pdf"
        extracted.save(out, garbage=4, deflate=True)
        extracted.close()
        return out
    elif operation == "duplicate_pages":
        for page_index in reversed(pages):
            doc.copy_page(page_index, to=page_index + 1)
    elif operation == "rearrange_pages":
        order = parse_pages(request.form.get("order") or request.form.get("value"), len(doc))
        if len(order) != len(doc) or sorted(order) != list(range(len(doc))):
            raise ValueError("Rearrange order must include every page exactly once, such as 2,1,3.")
        doc.select(order)
    elif operation == "insert_blank_page":
        after = int(clamp_float(request.form.get("insert_after"), 0, len(doc), len(doc)))
        width = doc[0].rect.width
        height = doc[0].rect.height
        doc.new_page(pno=after, width=width, height=height)
    elif operation == "remove_annotations":
        for page_index in pages:
            page = doc[page_index]
            for annot in list(page.annots() or []):
                page.delete_annot(annot)
    elif operation == "flatten_page":
        flattened = fitz.open()
        for page_index in range(len(doc)):
            page = doc[page_index]
            if page_index in pages:
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False, annots=True)
                new_page = flattened.new_page(width=page.rect.width, height=page.rect.height)
                new_page.insert_image(new_page.rect, stream=pix.tobytes("png"))
            else:
                flattened.insert_pdf(doc, from_page=page_index, to_page=page_index)
        doc.close()
        out = OUTPUTS / f"{source.stem}-{operation}-{datetime.now().strftime('%H%M%S%f')}.pdf"
        flattened.save(out, garbage=4, deflate=True)
        flattened.close()
        return out
    out = OUTPUTS / f"{source.stem}-{operation}-{datetime.now().strftime('%H%M%S%f')}.pdf"
    doc.save(out, garbage=4, deflate=True)
    doc.close()
    return out


def add_text_markup(page, text: str, color: tuple[float, float, float], kind: str):
    if not text.strip():
        raise ValueError("Enter exact text to mark up.")
    matches = page.search_for(text)
    if not matches:
        raise ValueError("The text was not found on the selected pages.")
    for match in matches:
        annot = page.add_underline_annot(match) if kind == "underline" else page.add_strikeout_annot(match)
        annot.set_colors(stroke=color)
        annot.update()


def form_rect() -> tuple[float, float, float, float]:
    x = clamp_float(request.form.get("x"), 0, 100, 10)
    y = clamp_float(request.form.get("y"), 0, 100, 10)
    width = clamp_float(request.form.get("width"), 1, 100, 35)
    height = clamp_float(request.form.get("height"), 1, 100, 12)
    return x, y, width, height


def scale_rect_to_page(rect: tuple[float, float, float, float], page_rect) -> fitz.Rect:
    x, y, width, height = rect
    left = page_rect.width * x / 100
    top = page_rect.height * y / 100
    right = min(page_rect.width, left + page_rect.width * width / 100)
    bottom = min(page_rect.height, top + page_rect.height * height / 100)
    return fitz.Rect(left, top, right, bottom)


def clamp_float(value: str | None, minimum: float, maximum: float, default: float) -> float:
    try:
        parsed = float(value) if value not in {None, ""} else default
    except ValueError:
        parsed = default
    return max(minimum, min(maximum, parsed))


def hex_to_rgb(value: str) -> tuple[float, float, float]:
    cleaned = value.strip().lstrip("#")
    if len(cleaned) != 6:
        cleaned = "17212b"
    try:
        return tuple(int(cleaned[i:i + 2], 16) / 255 for i in (0, 2, 4))
    except ValueError:
        return (0.09, 0.13, 0.17)


def align_value(value: str | None) -> int:
    return {"left": 0, "center": 1, "right": 2, "justify": 3}.get(value or "left", 0)


def build_watermark(text: str) -> Path:
    out = OUTPUTS / f"watermark-{datetime.now().strftime('%H%M%S%f')}.pdf"
    c = canvas.Canvas(str(out), pagesize=letter)
    width, height = letter
    c.saveState()
    c.translate(width / 2, height / 2)
    c.rotate(35)
    c.setFillColorRGB(0.85, 0.08, 0.16, alpha=0.22)
    c.setFont("Helvetica-Bold", 56)
    c.drawCentredString(0, 0, text[:60])
    c.restoreState()
    c.save()
    return out


@app.get("/download/<path:filename>")
def download(filename: str):
    return send_from_directory(OUTPUTS, filename, as_attachment=True)


@app.get("/preview/<path:filename>")
def preview_output(filename: str):
    return send_from_directory(OUTPUTS, filename, as_attachment=False)


@app.post("/api/chat")
def chat_about_file():
    try:
        payload = request.get_json(force=True)
        filename = secure_filename(payload.get("filename", ""))
        question = (payload.get("question") or "").strip()
        if not filename:
            raise ValueError("Choose a generated file before asking the assistant.")
        if not question:
            raise ValueError("Ask a question about the generated file.")
        path = (OUTPUTS / filename).resolve()
        if OUTPUTS.resolve() not in path.parents or not path.exists():
            raise ValueError("The generated file was not found.")
        profile = describe_generated_file(path)
        history = CHAT_HISTORY.setdefault(filename, [])
        answer, mode, references = answer_from_profile(profile, question, history)
        history.append({"question": question, "answer": answer})
        del history[:-8]
        return jsonify({
            "answer": answer,
            "mode": mode,
            "filename": filename,
            "profile": profile["summary"],
            "references": references,
            "turn_number": len(history),
            "is_follow_up": len(history) > 1,
        })
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


def describe_generated_file(path: Path) -> dict:
    suffix = path.suffix.lower()
    text = ""
    details: list[str] = []
    if suffix == ".pdf" and PdfReader is not None:
        reader = PdfReader(str(path))
        pages = len(reader.pages)
        text = "\n".join(page.extract_text() or "" for page in reader.pages)
        details.append(f"{pages} PDF page{'s' if pages != 1 else ''}")
    elif suffix == ".docx" and Document is not None:
        doc = Document(str(path))
        text = "\n".join(paragraph.text for paragraph in doc.paragraphs)
        details.append(f"{len(doc.paragraphs)} Word paragraph{'s' if len(doc.paragraphs) != 1 else ''}")
    elif suffix == ".pptx" and Presentation is not None:
        deck = Presentation(str(path))
        slide_text = []
        for slide in deck.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    slide_text.append(shape.text)
        text = "\n".join(slide_text)
        details.append(f"{len(deck.slides)} PowerPoint slide{'s' if len(deck.slides) != 1 else ''}")
    elif suffix == ".xlsx" and pd is not None:
        workbook = pd.read_excel(path, sheet_name=None)
        rows = 0
        chunks = []
        for sheet, frame in workbook.items():
            rows += len(frame)
            chunks.append(f"Sheet {sheet}:\n{frame.head(40).to_string(index=False)}")
        text = "\n\n".join(chunks)
        details.append(f"{len(workbook)} sheet{'s' if len(workbook) != 1 else ''}, {rows} row{'s' if rows != 1 else ''}")
    elif suffix in {".txt", ".csv", ".json", ".ipynb", ".html", ".htm"}:
        text = path.read_text(encoding="utf-8", errors="ignore")
        details.append("text-readable file")
    elif suffix == ".zip":
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
        details.append(f"ZIP archive with {len(names)} item{'s' if len(names) != 1 else ''}")
        text = "\n".join(names[:200])
    else:
        details.append(f"{suffix.lstrip('.').upper() or 'unknown'} file")

    cleaned = clean_text(text)
    words = re.findall(r"\b[\w'-]+\b", cleaned)
    summary = {
        "name": path.name,
        "type": suffix.lstrip(".") or "unknown",
        "size": path.stat().st_size,
        "details": ", ".join(details),
        "word_count": len(words),
        "has_text": bool(cleaned),
    }
    indexed_text = cleaned[:120000]
    return {
        "path": str(path),
        "text": indexed_text,
        "chunks": build_source_chunks(indexed_text),
        "summary": summary,
    }


def answer_from_profile(profile: dict, question: str, history: list[dict[str, str]] | None = None) -> tuple[str, str, list[dict]]:
    text = profile["text"]
    summary = profile["summary"]
    chunks = profile.get("chunks", [])
    lowered = question.lower()
    resolved_question = resolve_follow_up(question, history or [])
    is_follow_up_phrase = lowered.startswith(("what about", "and ", "also", "that", "it"))
    if not is_follow_up_phrase and any(term in lowered for term in ["summary", "summarize", "overview", "about"]):
        if not text:
            return f"{summary['name']} is a {summary['details']}. I could not extract readable text from it.", "notebooklm-local", []
        references = retrieve_chunks(chunks, resolved_question, limit=5)
        if not references:
            references = chunks[:3]
        return synthesize_summary(profile, references), "notebooklm-local", format_references(references)
    if any(word in lowered for word in ["how many", "count", "number"]):
        references = retrieve_chunks(chunks, resolved_question, limit=5)
        return synthesize_answer(resolved_question, references, summary, text), "notebooklm-local", format_references(references)
    if any(term in lowered for term in ["page", "slide", "sheet", "size", "type", "word count", "details"]):
        return (
            f"File: {summary['name']}\n"
            f"Type: {summary['type'].upper()}\n"
            f"Details: {summary['details']}\n"
            f"Size: {format_bytes(summary['size'])}\n"
            f"Extracted words: {summary['word_count']}"
        ), "notebooklm-local", []
    if not text:
        return f"I can see the file metadata, but I cannot extract readable text from this {summary['type'].upper()} output.", "notebooklm-local", []

    references = retrieve_chunks(chunks, resolved_question, limit=6)
    if references:
        llm_answer = answer_with_local_llm(profile, resolved_question, references, history or [])
        if llm_answer:
            return llm_answer, "local-llm", format_references(references)
        return synthesize_answer(resolved_question, references, summary, text), "notebooklm-local", format_references(references)
    return (
        "I could not find enough evidence in the extracted text to answer that confidently. "
        f"Useful context from the beginning of the file:\n\n{first_sentences(text, 3)}"
    ), "notebooklm-local", []


def synthesize_summary(profile: dict, references: list[dict] | None = None) -> str:
    text = profile["text"]
    summary = profile["summary"]
    source_text = " ".join(ref["text"] for ref in references) if references else text
    sentences = score_sentences(source_text, meaningful_terms(text[:1000]))[:5]
    if not sentences:
        sentences = [first_sentences(text, 4)]
    return (
        f"Short answer: this generated file is a {summary['details']} with about "
        f"{summary['word_count']} readable words.\n\n"
        "What it appears to contain:\n"
        + "\n".join(f"- {sentence} [{index + 1}]" for index, sentence in enumerate(sentences[:4]))
    )


def synthesize_answer(question: str, references: list[dict], summary: dict, full_text: str) -> str:
    lowered = question.lower()
    evidence = [ref["text"] for ref in references[:4]]
    if any(word in lowered for word in ["how many", "count", "number"]):
        direct = infer_count_answer(question, full_text)
    elif any(word in lowered for word in ["yes", "no", "does", "is there", "has", "have", "contains", "include"]):
        direct = yes_no_answer(question, evidence)
    elif any(word in lowered for word in ["why", "reason", "explain"]):
        direct = explanatory_answer(evidence)
    elif any(word in lowered for word in ["list", "points", "items", "steps", "features"]):
        direct = list_answer(evidence)
    elif any(word in lowered for word in ["date", "deadline", "when", "time"]):
        direct = date_answer(evidence)
    elif any(word in lowered for word in ["amount", "price", "cost", "total", "salary", "percentage", "percent"]):
        direct = number_answer(evidence)
    else:
        direct = build_direct_answer(question, evidence)
    cited_direct = add_citation_marker(direct, references)
    return (
        f"Answer: {cited_direct}\n\n"
        "Evidence I used:\n"
        + "\n".join(f"[{index + 1}] {ref['text']}" for index, ref in enumerate(references[:4]))
        + f"\n\nContext: {summary['details']}, {summary['word_count']} extracted words."
    )


def build_direct_answer(question: str, evidence: list[str]) -> str:
    if not evidence:
        return "I do not have enough extracted content to answer confidently."
    compact = " ".join(evidence[:2])
    keywords = meaningful_terms(question)
    if keywords:
        focused = extract_clause(compact, keywords)
        if focused:
            return focused
    return trim_answer(compact, 520)


def yes_no_answer(question: str, evidence: list[str]) -> str:
    keywords = meaningful_terms(question)
    combined = " ".join(evidence).lower()
    missing = [keyword for keyword in keywords if keyword not in combined]
    if keywords and not missing:
        return "Yes. The extracted file text supports that."
    if evidence:
        return "Partially. I found related evidence, but not every part of the question is explicitly confirmed."
    return "No clear evidence was found in the extracted text."


def explanatory_answer(evidence: list[str]) -> str:
    if not evidence:
        return "The file does not provide enough text to explain that confidently."
    connectors = ["because", "therefore", "so", "due to", "as a result", "since"]
    for passage in evidence:
        if any(connector in passage.lower() for connector in connectors):
            return trim_answer(passage, 520)
    return "The file points to this explanation: " + trim_answer(" ".join(evidence[:2]), 520)


def list_answer(evidence: list[str]) -> str:
    items = []
    for passage in evidence:
        pieces = re.split(r"(?:;|\n| • | - )", passage)
        for piece in pieces:
            cleaned = piece.strip(" .,:;-")
            if len(cleaned) > 8 and cleaned not in items:
                items.append(cleaned)
    if not items:
        return "I could not identify a clear list in the extracted text."
    return "\n".join(f"- {trim_answer(item, 180)}" for item in items[:8])


def date_answer(evidence: list[str]) -> str:
    combined = " ".join(evidence)
    patterns = [
        r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+\d{2,4}\b",
        r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b",
        r"\b\d{4}-\d{2}-\d{2}\b",
        r"\b(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday)\b",
    ]
    found = []
    for pattern in patterns:
        found.extend(re.findall(pattern, combined, flags=re.IGNORECASE))
    if found:
        unique = list(dict.fromkeys(found))
        return "Relevant date/time information I found: " + ", ".join(unique[:8])
    return "I found related text, but no clear date or time value."


def number_answer(evidence: list[str]) -> str:
    combined = " ".join(evidence)
    found = re.findall(r"(?:[$₹€£]\s*)?\b\d+(?:,\d{3})*(?:\.\d+)?%?\b", combined)
    if found:
        unique = list(dict.fromkeys(found))
        return "Relevant numeric values I found: " + ", ".join(unique[:10])
    return "I found related text, but no clear numeric value."


def infer_count_answer(question: str, text: str) -> str:
    term_candidates = meaningful_terms(question)
    if not term_candidates:
        return "I found related content, but the question does not specify what to count."
    combined = text.lower()
    counts = {term: len(re.findall(rf"\b{re.escape(term)}\b", combined)) for term in term_candidates}
    term, count = max(counts.items(), key=lambda item: item[1])
    return f"I found {count} visible mention{'s' if count != 1 else ''} of '{term}' in the extracted file text."


def extract_clause(text: str, keywords: list[str]) -> str:
    clauses = re.split(r"(?<=[.!?;])\s+|,\s+", text)
    ranked = []
    for clause in clauses:
        score = sum(1 for keyword in keywords if keyword in clause.lower())
        if score:
            ranked.append((score, len(clause), clause.strip()))
    if not ranked:
        return ""
    ranked.sort(key=lambda item: (-item[0], item[1]))
    return trim_answer(ranked[0][2], 520)


def trim_answer(text: str, limit: int) -> str:
    cleaned = clean_text(text)
    if len(cleaned) <= limit:
        return cleaned
    return cleaned[:limit - 3].rstrip() + "..."


def score_sentences(text: str, keywords: list[str]) -> list[str]:
    sentences = [part.strip() for part in re.split(r"(?<=[.!?])\s+", text) if part.strip()]
    if not sentences:
        return []
    if not keywords:
        return sentences[:5]
    ranked = []
    for index, sentence in enumerate(sentences):
        score = sum(1 for keyword in keywords if keyword in sentence.lower())
        if score:
            ranked.append((score, -index, sentence[:500]))
    ranked.sort(reverse=True)
    return [sentence for _, _, sentence in ranked]


def build_source_chunks(text: str, target_words: int = 110, overlap_words: int = 28) -> list[dict]:
    words = re.findall(r"\S+", text)
    if not words:
        return []
    chunks = []
    step = max(1, target_words - overlap_words)
    for start in range(0, len(words), step):
        chunk_words = words[start:start + target_words]
        if not chunk_words:
            continue
        chunk_text = " ".join(chunk_words)
        chunks.append({
            "id": f"chunk-{len(chunks) + 1}",
            "index": len(chunks) + 1,
            "start_word": start,
            "end_word": start + len(chunk_words),
            "text": chunk_text,
            "terms": term_frequency(chunk_text),
        })
        if start + target_words >= len(words):
            break
    return chunks


def retrieve_chunks(chunks: list[dict], question: str, limit: int = 5) -> list[dict]:
    if not chunks:
        return []
    query_terms = meaningful_terms(question)
    if not query_terms:
        return chunks[:limit]
    idf = inverse_document_frequency(chunks)
    ranked = []
    for chunk in chunks:
        score = 0.0
        terms = chunk["terms"]
        text_lower = chunk["text"].lower()
        for term in query_terms:
            if term in terms:
                score += (1 + terms[term]) * idf.get(term, 1.0)
            elif term in text_lower:
                score += 0.8
        phrase_bonus = sum(1 for phrase in query_phrases(question) if phrase in text_lower)
        score += phrase_bonus * 2.5
        if score > 0:
            item = dict(chunk)
            item["score"] = round(score, 3)
            ranked.append(item)
    ranked.sort(key=lambda item: item["score"], reverse=True)
    return ranked[:limit]


def term_frequency(text: str) -> dict[str, int]:
    counts: dict[str, int] = {}
    for term in meaningful_terms(text):
        counts[term] = counts.get(term, 0) + 1
    return counts


def inverse_document_frequency(chunks: list[dict]) -> dict[str, float]:
    doc_count = max(1, len(chunks))
    seen_terms = set().union(*(chunk["terms"].keys() for chunk in chunks))
    return {
        term: 1.0 + (doc_count / (1 + sum(1 for chunk in chunks if term in chunk["terms"])))
        for term in seen_terms
    }


def query_phrases(question: str) -> list[str]:
    quoted = re.findall(r'"([^"]+)"', question.lower())
    return [clean_text(item) for item in quoted if len(item.strip()) > 2]


def format_references(references: list[dict]) -> list[dict]:
    return [
        {
            "citation_number": index + 1,
            "chunk_id": ref["id"],
            "start_word": ref["start_word"],
            "end_word": ref["end_word"],
            "score": ref.get("score", 0),
            "cited_text": ref["text"][:700],
        }
        for index, ref in enumerate(references)
    ]


def add_citation_marker(answer: str, references: list[dict]) -> str:
    if not references or re.search(r"\[\d+\]$", answer.strip()):
        return answer
    count = min(2, len(references))
    markers = " ".join(f"[{index + 1}]" for index in range(count))
    return f"{answer} {markers}"


def local_llm_available() -> bool:
    try:
        ollama_tags()
        return True
    except Exception:
        return False


def ollama_tags() -> dict:
    with urllib.request.urlopen("http://127.0.0.1:11434/api/tags", timeout=2) as response:
        return json.loads(response.read().decode("utf-8"))


def choose_ollama_model() -> str | None:
    configured = os.environ.get("LOCAL_LLM_MODEL") or os.environ.get("OLLAMA_MODEL")
    if configured:
        return configured
    try:
        tags = ollama_tags()
    except Exception:
        return None
    models = [item.get("name", "") for item in tags.get("models", []) if item.get("name")]
    if not models:
        return None
    preferred = ["llama3.2", "llama3.1", "mistral", "gemma3", "qwen2.5", "phi3"]
    for name in models:
        if any(name.lower().startswith(prefix) for prefix in preferred):
            return name
    return models[0]


def answer_with_local_llm(profile: dict, question: str, references: list[dict], history: list[dict[str, str]]) -> str | None:
    model = choose_ollama_model()
    if not model:
        return None
    summary = profile["summary"]
    context = "\n\n".join(
        f"[{index + 1}] {ref['text']}"
        for index, ref in enumerate(references[:6])
    )
    conversation = "\n".join(
        f"User: {turn['question']}\nAssistant: {turn['answer'][:700]}"
        for turn in history[-3:]
    )
    prompt = (
        "You are ForgeConvert's free local document assistant. Answer the user's question using ONLY the cited "
        "source snippets. Think carefully, synthesize a useful answer, and cite claims with [1], [2], etc. "
        "If the snippets do not contain enough evidence, say that clearly and explain what is missing. "
        "Do not invent facts.\n\n"
        f"File metadata: {json.dumps(summary, ensure_ascii=False)}\n\n"
        f"Recent conversation:\n{conversation or 'No previous turns.'}\n\n"
        f"Source snippets:\n{context}\n\n"
        f"Question: {question}\n\n"
        "Answer:"
    )
    payload = {
        "model": model,
        "prompt": prompt,
        "stream": False,
        "options": {
            "temperature": 0.15,
            "top_p": 0.85,
            "num_ctx": 8192,
        },
    }
    request = urllib.request.Request(
        "http://127.0.0.1:11434/api/generate",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=90) as response:
            data = json.loads(response.read().decode("utf-8"))
    except (urllib.error.URLError, TimeoutError, json.JSONDecodeError):
        return None
    answer = clean_text(data.get("response", ""))
    if len(answer) < 8:
        return None
    if "[" not in answer and references:
        answer = add_citation_marker(answer, references)
    return answer


def resolve_follow_up(question: str, history: list[dict[str, str]]) -> str:
    if not history:
        return question
    lowered = question.lower().strip()
    follow_up_starters = ("what about", "and ", "also", "explain more", "elaborate", "why", "how so", "that", "it")
    if lowered.startswith(follow_up_starters) or len(meaningful_terms(question)) <= 2:
        previous = history[-1]["question"]
        return f"{previous}. Follow-up: {question}"
    return question


def clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def meaningful_terms(question: str) -> list[str]:
    stop = {"what", "where", "when", "which", "about", "from", "that", "this", "with", "file", "generated", "tell", "show", "find", "does", "have", "there", "please", "give", "summarize", "summary", "mention", "mentions", "mentioned", "contain", "contains", "include", "includes", "follow-up", "follow", "it", "its", "they", "them"}
    terms = [term.lower() for term in re.findall(r"[A-Za-z0-9][A-Za-z0-9'-]{2,}", question)]
    return [term for term in terms if term not in stop]


def find_relevant_passages(text: str, keywords: list[str]) -> list[str]:
    if not keywords:
        return [first_sentences(text, 3)]
    sentences = re.split(r"(?<=[.!?])\s+", text)
    ranked = []
    for sentence in sentences:
        score = sum(1 for keyword in keywords if keyword in sentence.lower())
        if score:
            ranked.append((score, sentence[:700]))
    ranked.sort(key=lambda item: item[0], reverse=True)
    return [sentence for _, sentence in ranked]


def first_sentences(text: str, count: int) -> str:
    sentences = [part.strip() for part in re.split(r"(?<=[.!?])\s+", text) if part.strip()]
    if not sentences:
        return text[:900]
    return " ".join(sentences[:count])[:1200]


def format_bytes(size: int) -> str:
    value = float(size)
    for unit in ["B", "KB", "MB", "GB"]:
        if value < 1024 or unit == "GB":
            return f"{value:.1f} {unit}" if unit != "B" else f"{int(value)} B"
        value /= 1024


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "5000")), debug=True)
