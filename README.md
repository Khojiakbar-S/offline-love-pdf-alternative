# OfflinePDF — 100% Offline PDF & Image Toolkit

A lightweight, fast, and completely offline desktop PDF utility for Windows. Process your images and PDF documents locally without uploading sensitive files to any external server.

## Features
- **Images to PDF:** Convert JPG, PNG, WebP, BMP, and TIFF images into a single or separate PDF files with customizable page orientation (Portrait/Landscape), page size (A4, Letter, Fit to Image), and margins.
- **PDF to Images:** Extract PDF pages into high-quality PNG or JPG images.
- **Merge PDF:** Combine multiple PDF documents into one.
- **Split PDF:** Extract specific page ranges or split every page into individual PDFs.
- **Rotate & Organize:** Visually reorder, rotate (90°/180°), or delete individual pages.
- **Compress PDF:** Reduce PDF file size locally with adjustable quality levels.
- **Protect / Unlock PDF:** Add password encryption or remove passwords from PDF files.

## Download (Windows)
No Python installation required. Go to the **[Releases](../../releases)** section on the right and download the standalone `OfflinePDF.exe` executable.

## Build from Source
If you want to run or compile the application from source:

```bash
pip install -r requirements.txt
pyinstaller --noconsole --onefile --name "OfflinePDF" app.py
```

## Privacy & Security
100% client-side local processing. Zero internet connection required, zero telemetry, and zero cloud uploads.
