# 🦊 KitsunePDF — 100% Offline PDF, Image & Office Studio

A fast, lightweight, and completely offline desktop PDF utility for Windows. Process your PDFs, images, and Office documents locally without uploading sensitive files to any external server.

![KitsunePDF Interface](screenshot.png)

## ✨ Features

* **Images to PDF:** Convert JPG, PNG, WebP, BMP, and TIFF images into a single or separate PDF files with customizable page orientation, size (A4, Letter, Fit to Image), and margins.
* **PDF to Images:** Extract PDF pages into high-quality PNG or JPG images.
* **Merge PDF:** Combine multiple PDF documents in the exact order you want.
* **Split PDF:** Extract specific page ranges or burst every page into individual PDFs.
* **Rotate & Delete Pages:** Visually reorder, rotate (90°/180°), or delete individual pages.
* **Compress PDF:** Shrink PDF file size locally with adjustable quality control.
* **Protect / Unlock PDF:** Add password encryption or remove passwords from PDF files.
* **Combine PDF & Images:** Mix PDF pages and images in any order into one unified PDF.
* **Office ↔ PDF:** Convert Word (`.docx`), Excel (`.xlsx`), PowerPoint (`.pptx`), and `.txt` files to/from PDF.
* **Scan & Share PDF:** Capture via camera/scanner, enhance pages, and share locally.

## 📥 Download & Install (Windows)

No Python installation required:
1. Go to the [Releases](https://github.com) section on the right.
2. Download **`KitsunePDF_Setup.exe`**.
3. Run the installer and launch **KitsunePDF** from your Desktop or Start Menu.

> **Note for Office Conversion:** For 100% layout and table preservation when converting Word/Excel/PowerPoint files to PDF, having Microsoft Office or LibreOffice installed on your PC is recommended. Otherwise, the built-in Python engine will extract text automatically.

## 🛠️ Build from Source

```bash
pip install -r requirements.txt
pyinstaller --noconsole --onedir --icon=icon.ico --add-data "icon.ico;." --name "KitsunePDF" app.py
```

## 🔒 Privacy & Security

100% client-side local processing. Zero internet connection required, zero telemetry, and zero cloud uploads.

## 💎 Pricing

* **Community Edition:** **$0.00** (Free forever, open-source under MIT License)
* **Enterprise Billionaire Edition:** **$999.99** *(100% identical to the free version — exclusively for people who have too much money and don't know where to spend it 😎)*
Want to buy the Billionaire Edition, support the project, or suggest a feature? Contact me on Telegram: **[@Saloxiddinov_Xojiakbar](https://t.me/Saloxiddinov_Xojiakbar)**
