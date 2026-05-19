# Apex File Converter

Universal File Conversion Tool — supports **50+ file formats** across Documents, Spreadsheets, Presentations, Images, Audio, Video, Archives, Ebooks, CAD, and more. Built with a professional PyQt5 GUI with tabs, batch conversion, and progress tracking.

## Features
- **50+ file formats** across 10 categories
- **Batch conversion** — convert multiple files at once
- **Tab-based interface** — Documents, Images, Audio, Video, Archives, Data
- **Drag & drop** support
- **Quality settings** — adjustable for images and audio
- **Progress tracking** with progress bars
- **Dark-themed professional UI**
- Output folder management
- Conversion history and logs

## Supported Formats

| Category | Formats |
|----------|---------|
| **Documents** | PDF, DOCX, TXT, ODT, RTF, HTML, XML, JSON |
| **Spreadsheets** | CSV, XLSX, XLS, ODS |
| **Presentations** | PPTX, PPT, ODP |
| **Images** | JPG, JPEG, PNG, WebP, BMP, GIF, TIFF, ICO, SVG, PSD, RAW, HEIC |
| **Audio** | MP3, WAV, FLAC, OGG, AAC, WMA, M4A |
| **Video** | MP4, AVI, MKV, MOV, WebM, FLV, WMV |
| **Archives** | ZIP, TAR, GZ, 7Z, RAR |
| **Ebooks** | EPUB, MOBI, AZW3 |
| **CAD** | DXF, STL |

## Requirements
- Python 3.6+
- Linux-based OS (Parrot OS, Kali, Ubuntu, Debian, Mint)
- sudo privileges for system tools

## Quick Install

### Option 1: One-Command Install
```bash
git clone https://github.com/Vinnias-3/apex-file-converter.git
cd apex-file-converter
chmod +x install.sh
./install.sh
Option 2: Manual Install
bash
# Clone the repo
git clone https://github.com/Vinnias-3/apex-file-converter.git
cd apex-file-converter

# Install Python dependencies
pip3 install PyQt5 pillow reportlab pypdf2 pdf2image python-docx openpyxl pandas ffmpeg-python mutagen natsort --break-system-packages

# Install system tools
sudo apt install ffmpeg imagemagick poppler-utils -y

# Run the converter
python3 main.py
What the Installer Does
Checks Python3 installation

Installs all Python libraries (PyQt5, Pillow, reportlab, pypdf2, python-docx, openpyxl, pandas, ffmpeg-python, mutagen)

Installs system tools (ffmpeg, imagemagick, poppler-utils)

Creates a desktop entry in Applications → Utilities

Generates an uninstaller

How to Run
After installation:

bash
python3 main.py
Or find Apex File Converter in your Applications → Utilities menu.

Project Structure
text
apex-file-converter/
├── main.py          # Main application with PyQt5 GUI (51 format definitions)
├── modules/         # Conversion engine modules
├── icons/           # Application icons
├── logs/            # Conversion logs
├── output/          # Converted files output
├── temp/            # Temporary files during conversion
├── install.sh       # Automated installer
└── uninstall.sh     # Clean removal script
Uninstall
bash
chmod +x uninstall.sh
./uninstall.sh
This removes the desktop entry and deletes the tool folder.

Tech Stack
Python 3 — Core language

PyQt5 — Professional GUI framework

Pillow — Image processing

ffmpeg — Audio/Video conversion

pypdf2 / pdf2docx — PDF manipulation

python-docx / openpyxl / pandas — Office document handling

mutagen — Audio metadata

Author
Vinnius Mbuthia

GitHub: Vinnias-3

Portfolio: vinnius-portfolio-4bcd.vercel.app

Email: techglobal824@gmail.com

License
MIT — Free to use, modify, and distribute.
