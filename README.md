# ForgeConvert Studio

A local full-stack file converter with a polished browser UI and a Flask backend.

## Features

- Word, Excel, and PowerPoint to PDF through LibreOffice headless.
- Jupyter notebook to PDF through `jupyter nbconvert`.
- PDF to Word through `pdf2docx`.
- PDF to PowerPoint by placing each PDF page as a slide image.
- PDF to Excel by extracting page text into an `.xlsx` workbook.
- PDF to notebook scaffold by extracting page text into markdown cells.
- PDF to page images as a ZIP archive.
- Acrobat-style object editor with direct text editing, browser spellcheck, paragraph reflow, font controls, and local OCR.
- Move, resize, crop, rotate, replace, or delete PDF images, with direct Photoshop handoff when Photoshop is installed.
- Insert and reorder pages, draw page crops, split edited pages, and add headers, footers, watermarks, and page numbers.
- Add web links, internal-page action buttons, and embedded video or audio attachments.

## Setup

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python app.py
```

Open `http://127.0.0.1:5000`.

## System Dependencies

Install LibreOffice for Office document conversion:

https://www.libreoffice.org/download/download-libreoffice/

Notebook PDF export may also need a PDF engine supported by nbconvert, such as a TeX distribution or Chromium-based exporter. The app health chips show which engines are available on your machine.

Local OCR is provided by `rapidocr-onnxruntime` from `requirements.txt`; no cloud API or paid key is required. For Photoshop handoff, install Adobe Photoshop in its standard Windows location or set `PHOTOSHOP_PATH` to the full path of `Photoshop.exe` before starting the app.

## Notes

PDF text is reconstructed from positioned text blocks. Reflow is constrained to each resized block rather than rebuilding an entire document like a word processor. OCR font matching uses the closest font already present in the document and falls back to Arial when a scan has no embedded font information. Embedded media playback depends on the PDF viewer; unsupported viewers still expose the original media as an attachment.

##App
<img width="631" height="311" alt="image" src="https://github.com/user-attachments/assets/3481e6c5-f566-4a62-9485-473174aefcc5" />

