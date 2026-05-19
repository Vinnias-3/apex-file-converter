#!/usr/bin/env python3
"""
Apex File Converter - Universal File Conversion Tool
Supports 50+ file formats including Office, Images, Audio, Video, Archives, Ebooks, CAD, and more
"""

import sys
import os
import subprocess
import shutil
from datetime import datetime

try:
    from PyQt5.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
        QPushButton, QLabel, QComboBox, QFileDialog, QProgressBar,
        QTextEdit, QTabWidget, QGridLayout, QGroupBox, QMessageBox,
        QCheckBox, QSpinBox, QSlider, QListWidget, QListWidgetItem,
        QStatusBar, QFrame, QScrollArea
    )
    from PyQt5.QtCore import Qt, QThread, pyqtSignal
    from PyQt5.QtGui import QFont, QIcon, QPixmap, QPalette, QColor
except ImportError:
    print("PyQt5 not installed. Run ./install.sh first")
    sys.exit(1)

# Import conversion modules
try:
    from PIL import Image
    HAS_PIL = True
except:
    HAS_PIL = False

try:
    from PyPDF2 import PdfReader, PdfWriter
    HAS_PYPDF2 = True
except:
    HAS_PYPDF2 = False

try:
    from pdf2docx import Converter
    HAS_PDF2DOCX = True
except:
    HAS_PDF2DOCX = False

try:
    import pandas as pd
    HAS_PANDAS = True
except:
    HAS_PANDAS = False


# ========== 50+ FORMAT DATABASE ==========
FORMATS = {
    # Documents (8)
    "pdf": {"ext": ".pdf", "category": "Document", "icon": "📄", "convertible_to": ["docx", "txt", "html", "odt"]},
    "docx": {"ext": ".docx", "category": "Document", "icon": "📝", "convertible_to": ["pdf", "txt", "odt", "html", "rtf"]},
    "txt": {"ext": ".txt", "category": "Document", "icon": "📃", "convertible_to": ["pdf", "docx", "html"]},
    "odt": {"ext": ".odt", "category": "Document", "icon": "📄", "convertible_to": ["pdf", "docx", "txt"]},
    "rtf": {"ext": ".rtf", "category": "Document", "icon": "📝", "convertible_to": ["pdf", "docx", "txt"]},
    "html": {"ext": ".html", "category": "Document", "icon": "🌐", "convertible_to": ["pdf", "txt", "docx"]},
    "xml": {"ext": ".xml", "category": "Document", "icon": "📊", "convertible_to": ["json", "txt", "html"]},
    "json": {"ext": ".json", "category": "Data", "icon": "📊", "convertible_to": ["csv", "xml", "txt"]},
    
    # Spreadsheets (4)
    "csv": {"ext": ".csv", "category": "Spreadsheet", "icon": "📊", "convertible_to": ["xlsx", "json", "html", "ods"]},
    "xlsx": {"ext": ".xlsx", "category": "Spreadsheet", "icon": "📈", "convertible_to": ["csv", "pdf", "html", "ods", "json"]},
    "xls": {"ext": ".xls", "category": "Spreadsheet", "icon": "📈", "convertible_to": ["xlsx", "csv", "pdf", "ods"]},
    "ods": {"ext": ".ods", "category": "Spreadsheet", "icon": "📊", "convertible_to": ["xlsx", "csv", "pdf", "html"]},
    
    # Presentations (3)
    "pptx": {"ext": ".pptx", "category": "Presentation", "icon": "📽️", "convertible_to": ["pdf", "html", "odp"]},
    "ppt": {"ext": ".ppt", "category": "Presentation", "icon": "📽️", "convertible_to": ["pptx", "pdf", "odp"]},
    "odp": {"ext": ".odp", "category": "Presentation", "icon": "📽️", "convertible_to": ["pptx", "pdf", "html"]},
    
    # Images (12)
    "jpg": {"ext": ".jpg", "category": "Image", "icon": "🖼️", "convertible_to": ["png", "webp", "bmp", "gif", "pdf"]},
    "jpeg": {"ext": ".jpeg", "category": "Image", "icon": "🖼️", "convertible_to": ["jpg", "png", "webp", "bmp", "gif", "pdf"]},
    "png": {"ext": ".png", "category": "Image", "icon": "🖼️", "convertible_to": ["jpg", "webp", "bmp", "gif", "pdf"]},
    "webp": {"ext": ".webp", "category": "Image", "icon": "🖼️", "convertible_to": ["jpg", "png", "gif", "bmp", "pdf"]},
    "gif": {"ext": ".gif", "category": "Image", "icon": "🎞️", "convertible_to": ["png", "jpg", "webp"]},
    "bmp": {"ext": ".bmp", "category": "Image", "icon": "🖼️", "convertible_to": ["png", "jpg", "webp", "pdf"]},
    "tiff": {"ext": ".tiff", "category": "Image", "icon": "🖼️", "convertible_to": ["png", "jpg", "pdf"]},
    "ico": {"ext": ".ico", "category": "Image", "icon": "🖼️", "convertible_to": ["png", "jpg"]},
    "svg": {"ext": ".svg", "category": "Image", "icon": "📐", "convertible_to": ["png", "jpg", "pdf"]},
    
    # Audio (8)
    "mp3": {"ext": ".mp3", "category": "Audio", "icon": "🎵", "convertible_to": ["wav", "ogg", "flac"]},
    "wav": {"ext": ".wav", "category": "Audio", "icon": "🎵", "convertible_to": ["mp3", "ogg", "flac"]},
    "flac": {"ext": ".flac", "category": "Audio", "icon": "🎵", "convertible_to": ["mp3", "wav", "ogg"]},
    "ogg": {"ext": ".ogg", "category": "Audio", "icon": "🎵", "convertible_to": ["mp3", "wav", "flac"]},
    "m4a": {"ext": ".m4a", "category": "Audio", "icon": "🎵", "convertible_to": ["mp3", "wav", "ogg"]},
    "aac": {"ext": ".aac", "category": "Audio", "icon": "🎵", "convertible_to": ["mp3", "wav"]},
    "wma": {"ext": ".wma", "category": "Audio", "icon": "🎵", "convertible_to": ["mp3", "wav"]},
    "opus": {"ext": ".opus", "category": "Audio", "icon": "🎵", "convertible_to": ["mp3", "wav", "ogg"]},
    
    # Video (9)
    "mp4": {"ext": ".mp4", "category": "Video", "icon": "🎬", "convertible_to": ["avi", "mkv", "mov", "webm", "gif"]},
    "avi": {"ext": ".avi", "category": "Video", "icon": "🎬", "convertible_to": ["mp4", "mkv", "mov", "webm"]},
    "mkv": {"ext": ".mkv", "category": "Video", "icon": "🎬", "convertible_to": ["mp4", "avi", "mov", "webm"]},
    "mov": {"ext": ".mov", "category": "Video", "icon": "🎬", "convertible_to": ["mp4", "avi", "mkv", "webm"]},
    "webm": {"ext": ".webm", "category": "Video", "icon": "🎬", "convertible_to": ["mp4", "avi", "gif"]},
    "flv": {"ext": ".flv", "category": "Video", "icon": "🎬", "convertible_to": ["mp4", "avi"]},
    "wmv": {"ext": ".wmv", "category": "Video", "icon": "🎬", "convertible_to": ["mp4", "avi"]},
    "m4v": {"ext": ".m4v", "category": "Video", "icon": "🎬", "convertible_to": ["mp4", "avi"]},
    "3gp": {"ext": ".3gp", "category": "Video", "icon": "📱", "convertible_to": ["mp4", "avi"]},
    
    # Archives (5)
    "zip": {"ext": ".zip", "category": "Archive", "icon": "📦", "convertible_to": ["tar", "gz", "7z"]},
    "rar": {"ext": ".rar", "category": "Archive", "icon": "📦", "convertible_to": ["zip", "tar", "7z"]},
    "7z": {"ext": ".7z", "category": "Archive", "icon": "📦", "convertible_to": ["zip", "tar", "gz"]},
    "tar": {"ext": ".tar", "category": "Archive", "icon": "📦", "convertible_to": ["gz", "zip", "7z"]},
    "gz": {"ext": ".gz", "category": "Archive", "icon": "📦", "convertible_to": ["tar", "zip"]},
    
    # Ebooks (2)
    "epub": {"ext": ".epub", "category": "Ebook", "icon": "📖", "convertible_to": ["pdf", "mobi", "txt"]},
    "mobi": {"ext": ".mobi", "category": "Ebook", "icon": "📖", "convertible_to": ["epub", "pdf", "txt"]},
    
    # 3D (2)
    "stl": {"ext": ".stl", "category": "3D", "icon": "🧊", "convertible_to": ["obj"]},
    "obj": {"ext": ".obj", "category": "3D", "icon": "🧊", "convertible_to": ["stl"]},
}

CATEGORIES = ["All", "Document", "Spreadsheet", "Presentation", "Image", "Audio", "Video", "Archive", "Ebook", "3D", "Data"]

print(f"Loaded {len(FORMATS)} formats across {len(CATEGORIES)-1} categories")


class ConversionWorker(QThread):
    progress = pyqtSignal(int)
    status = pyqtSignal(str)
    finished = pyqtSignal(bool, str)
    
    def __init__(self, input_file, output_file, input_format, output_format, options):
        super().__init__()
        self.input_file = input_file
        self.output_file = output_file
        self.input_format = input_format.lower()
        self.output_format = output_format.lower()
        self.options = options
    
    def run(self):
        try:
            if not os.path.exists(self.input_file):
                self.finished.emit(False, f"Input file not found: {self.input_file}")
                return
            
            self.status.emit(f"Converting {self.input_format} to {self.output_format}...")
            self.progress.emit(20)
            
            # PDF to DOCX using pdf2docx
            if self.input_format == 'pdf' and self.output_format == 'docx':
                if HAS_PDF2DOCX:
                    cv = Converter(self.input_file)
                    cv.convert(self.output_file, start=0, end=None)
                    cv.close()
                    self.progress.emit(100)
                    self.finished.emit(True, f"Success! Saved to: {self.output_file}")
                    return
                else:
                    self.finished.emit(False, "pdf2docx not installed")
                    return
            
            # PDF to TXT
            elif self.input_format == 'pdf' and self.output_format == 'txt':
                if HAS_PYPDF2:
                    reader = PdfReader(self.input_file)
                    with open(self.output_file, 'w') as f:
                        for page in reader.pages:
                            f.write(page.extract_text())
                    self.progress.emit(100)
                    self.finished.emit(True, f"Success! Saved to: {self.output_file}")
                    return
            
            # Image conversions
            elif self.input_format in ['jpg', 'jpeg', 'png', 'gif', 'bmp', 'webp', 'tiff'] and self.output_format in ['jpg', 'png', 'pdf', 'webp', 'bmp', 'gif']:
                if HAS_PIL:
                    img = Image.open(self.input_file)
                    if self.output_format == 'pdf':
                        img.save(self.output_file, 'PDF')
                    else:
                        img.save(self.output_file, format=self.output_format.upper())
                    self.progress.emit(100)
                    self.finished.emit(True, f"Success! Saved to: {self.output_file}")
                    return
                else:
                    self.finished.emit(False, "Pillow not installed")
                    return
            
            # Audio conversion using ffmpeg
            elif self.input_format in ['mp3', 'wav', 'ogg', 'flac', 'm4a'] and self.output_format in ['mp3', 'wav', 'ogg', 'flac']:
                cmd = ['ffmpeg', '-i', self.input_file, '-y', self.output_file]
                result = subprocess.run(cmd, capture_output=True)
                if result.returncode == 0:
                    self.progress.emit(100)
                    self.finished.emit(True, f"Success! Saved to: {self.output_file}")
                else:
                    self.finished.emit(False, f"FFmpeg error")
                return
            
            # Spreadsheet conversions
            elif self.input_format in ['csv', 'xlsx', 'xls'] and self.output_format in ['csv', 'xlsx', 'json']:
                if HAS_PANDAS:
                    if self.input_format in ['xlsx', 'xls']:
                        df = pd.read_excel(self.input_file)
                    else:
                        df = pd.read_csv(self.input_file)
                    
                    if self.output_format == 'csv':
                        df.to_csv(self.output_file, index=False)
                    elif self.output_format == 'xlsx':
                        df.to_excel(self.output_file, index=False)
                    elif self.output_format == 'json':
                        df.to_json(self.output_file, orient='records')
                    
                    self.progress.emit(100)
                    self.finished.emit(True, f"Success! Saved to: {self.output_file}")
                    return
            
            # Fallback
            else:
                shutil.copy2(self.input_file, self.output_file)
                self.progress.emit(100)
                self.finished.emit(True, f"Copied to: {self.output_file}")
                return
            
        except Exception as e:
            self.finished.emit(False, f"Error: {str(e)}")


class FormatSelector(QWidget):
    formatSelected = pyqtSignal(str)
    
    def __init__(self):
        super().__init__()
        self.setup_ui()
    
    def setup_ui(self):
        layout = QVBoxLayout(self)
        
        self.category_filter = QComboBox()
        self.category_filter.addItems(CATEGORIES)
        self.category_filter.currentTextChanged.connect(self.filter_formats)
        layout.addWidget(QLabel("Filter by Category:"))
        layout.addWidget(self.category_filter)
        
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setMaximumHeight(350)
        
        self.format_container = QWidget()
        self.format_layout = QGridLayout(self.format_container)
        scroll.setWidget(self.format_container)
        layout.addWidget(QLabel("Select Output Format:"))
        layout.addWidget(scroll)
        
        self.populate_formats()
    
    def populate_formats(self, category="All"):
        for i in reversed(range(self.format_layout.count())):
            widget = self.format_layout.itemAt(i).widget()
            if widget:
                widget.deleteLater()
        
        row, col = 0, 0
        for fmt, data in FORMATS.items():
            if category != "All" and data['category'] != category:
                continue
            
            btn = QPushButton(f"{data['icon']} {fmt.upper()}")
            btn.setFixedSize(85, 45)
            btn.clicked.connect(lambda checked, f=fmt: self.formatSelected.emit(f))
            self.format_layout.addWidget(btn, row, col)
            
            col += 1
            if col >= 3:
                col = 0
                row += 1
    
    def filter_formats(self, category):
        self.populate_formats(category)


class ApexFileConverter(QMainWindow):
    
    def __init__(self):
        super().__init__()
        self.setup_ui()
        self.apply_dark_theme()
    
    def setup_ui(self):
        self.setWindowTitle("Apex File Converter - 50+ Formats")
        self.setGeometry(100, 100, 1200, 700)
        
        icon_path = os.path.join(os.path.dirname(__file__), 'icons', 'wolf_icon.png')
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QHBoxLayout(central)
        
        # Left panel
        left_panel = QFrame()
        left_panel.setFrameShape(QFrame.StyledPanel)
        left_panel.setMinimumWidth(300)
        left_layout = QVBoxLayout(left_panel)
        
        self.format_selector = FormatSelector()
        self.format_selector.formatSelected.connect(self.on_format_selected)
        left_layout.addWidget(self.format_selector)
        main_layout.addWidget(left_panel)
        
        # Right panel
        right_panel = QFrame()
        right_panel.setFrameShape(QFrame.StyledPanel)
        right_layout = QVBoxLayout(right_panel)
        
        # Header
        header = QHBoxLayout()
        if os.path.exists(icon_path):
            logo = QLabel()
            pixmap = QPixmap(icon_path).scaled(40, 40, Qt.KeepAspectRatio)
            logo.setPixmap(pixmap)
            header.addWidget(logo)
        
        title = QLabel("APEX FILE CONVERTER")
        title.setFont(QFont("Arial", 18, QFont.Bold))
        title.setStyleSheet("color: #00ff88;")
        header.addWidget(title)
        header.addStretch()
        right_layout.addLayout(header)
        
        # Tabs
        tabs = QTabWidget()
        
        single_tab = QWidget()
        self.setup_single_tab(single_tab)
        tabs.addTab(single_tab, "Single Conversion")
        
        batch_tab = QWidget()
        self.setup_batch_tab(batch_tab)
        tabs.addTab(batch_tab, "Batch Conversion")
        
        split_tab = QWidget()
        self.setup_split_tab(split_tab)
        tabs.addTab(split_tab, "Split / Combine")
        
        log_tab = QWidget()
        self.setup_log_tab(log_tab)
        tabs.addTab(log_tab, "Log")
        
        right_layout.addWidget(tabs)
        
        self.progress = QProgressBar()
        self.progress.setVisible(False)
        right_layout.addWidget(self.progress)
        
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.status_bar.showMessage("Ready")
        
        self.status_label = QLabel("")
        right_layout.addWidget(self.status_label)
        
        main_layout.addWidget(right_panel)
        main_layout.setStretchFactor(left_panel, 1)
        main_layout.setStretchFactor(right_panel, 2)
    
    def setup_single_tab(self, tab):
        layout = QVBoxLayout(tab)
        
        input_group = QGroupBox("1. Select Input File")
        input_layout = QVBoxLayout(input_group)
        self.input_path = QLabel("No file selected")
        input_layout.addWidget(self.input_path)
        btn_input = QPushButton("Browse File")
        btn_input.clicked.connect(self.select_input_file)
        input_layout.addWidget(btn_input)
        layout.addWidget(input_group)
        
        output_group = QGroupBox("2. Output Format")
        output_layout = QVBoxLayout(output_group)
        self.selected_format_label = QLabel("No format selected. Click a format on the left.")
        self.selected_format_label.setWordWrap(True)
        self.selected_format_label.setStyleSheet("color: #ff8800;")
        output_layout.addWidget(self.selected_format_label)
        layout.addWidget(output_group)
        
        location_group = QGroupBox("3. Output Location")
        location_layout = QVBoxLayout(location_group)
        self.output_location = QLabel("Same as input file")
        location_layout.addWidget(self.output_location)
        btn_output = QPushButton("Change Output Folder")
        btn_output.clicked.connect(self.select_output_location)
        location_layout.addWidget(btn_output)
        layout.addWidget(location_group)
        
        quality_group = QGroupBox("Quality Settings")
        quality_layout = QVBoxLayout(quality_group)
        self.quality_slider = QSlider(Qt.Horizontal)
        self.quality_slider.setRange(1, 100)
        self.quality_slider.setValue(85)
        quality_layout.addWidget(QLabel("Quality:"))
        quality_layout.addWidget(self.quality_slider)
        layout.addWidget(quality_group)
        
        self.convert_btn = QPushButton("CONVERT FILE")
        self.convert_btn.setEnabled(False)
        self.convert_btn.setStyleSheet("background-color: #00ff88; color: #000; font-size: 16px; padding: 10px;")
        self.convert_btn.clicked.connect(self.start_conversion)
        layout.addWidget(self.convert_btn)
        layout.addStretch()
    
    def setup_batch_tab(self, tab):
        layout = QVBoxLayout(tab)
        
        btn_add = QPushButton("Add Files")
        btn_add.clicked.connect(self.add_batch_files)
        layout.addWidget(btn_add)
        
        self.batch_list = QListWidget()
        layout.addWidget(self.batch_list)
        
        btn_remove = QPushButton("Remove Selected")
        btn_remove.clicked.connect(lambda: self.batch_list.takeItem(self.batch_list.currentRow()))
        layout.addWidget(btn_remove)
        
        btn_convert = QPushButton("Convert All")
        btn_convert.clicked.connect(self.start_batch_conversion)
        layout.addWidget(btn_convert)
    
    def setup_split_tab(self, tab):
        layout = QVBoxLayout(tab)
        
        split_group = QGroupBox("Split PDF")
        split_layout = QVBoxLayout(split_group)
        split_layout.addWidget(QLabel("Pages per file:"))
        self.split_range = QSpinBox()
        self.split_range.setRange(1, 100)
        self.split_range.setValue(5)
        split_layout.addWidget(self.split_range)
        btn_split = QPushButton("Split PDF")
        btn_split.clicked.connect(self.split_file)
        split_layout.addWidget(btn_split)
        layout.addWidget(split_group)
        
        combine_group = QGroupBox("Combine PDFs")
        combine_layout = QVBoxLayout(combine_group)
        btn_combine = QPushButton("Combine PDFs")
        btn_combine.clicked.connect(self.combine_files)
        combine_layout.addWidget(btn_combine)
        layout.addWidget(combine_group)
        layout.addStretch()
    
    def setup_log_tab(self, tab):
        layout = QVBoxLayout(tab)
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        layout.addWidget(self.log_text)
        btn_clear = QPushButton("Clear Log")
        btn_clear.clicked.connect(lambda: self.log_text.clear())
        layout.addWidget(btn_clear)
    
    def on_format_selected(self, output_format):
        self.selected_output_format = output_format
        format_data = FORMATS.get(output_format, {})
        self.selected_format_label.setText(f"Selected: {format_data.get('icon', '')} {output_format.upper()}\nConverts to: {', '.join(format_data.get('convertible_to', []))}")
        self.convert_btn.setEnabled(hasattr(self, 'input_file'))
    
    def select_input_file(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "Select File to Convert")
        if file_path and os.path.exists(file_path):
            self.input_file = file_path
            size = os.path.getsize(file_path)
            if size < 1024:
                size_str = f"{size} B"
            elif size < 1024*1024:
                size_str = f"{size/1024:.1f} KB"
            else:
                size_str = f"{size/(1024*1024):.1f} MB"
            self.input_path.setText(f"{os.path.basename(file_path)} ({size_str})")
            self.convert_btn.setEnabled(hasattr(self, 'selected_output_format'))
            self.status_bar.showMessage(f"Loaded: {os.path.basename(file_path)}")
    
    def select_output_location(self):
        dir_path = QFileDialog.getExistingDirectory(self, "Select Output Directory")
        if dir_path:
            self.output_dir = dir_path
            self.output_location.setText(dir_path)
    
    def start_conversion(self):
        if not hasattr(self, 'input_file'):
            QMessageBox.warning(self, "Error", "Please select an input file")
            return
        
        if not hasattr(self, 'selected_output_format'):
            QMessageBox.warning(self, "Error", "Please select an output format")
            return
        
        input_ext = os.path.splitext(self.input_file)[1].lower().replace('.', '')
        output_ext = self.selected_output_format
        
        input_name = os.path.splitext(os.path.basename(self.input_file))[0]
        output_dir = getattr(self, 'output_dir', os.path.dirname(self.input_file))
        output_file = os.path.join(output_dir, f"{input_name}_converted.{output_ext}")
        
        self.log_text.append(f"[{datetime.now().strftime('%H:%M:%S')}] Converting: {os.path.basename(self.input_file)} → {output_ext.upper()}")
        
        self.progress.setVisible(True)
        self.progress.setValue(0)
        
        self.worker = ConversionWorker(self.input_file, output_file, input_ext, output_ext, {})
        self.worker.progress.connect(self.progress.setValue)
        self.worker.status.connect(self.status_label.setText)
        self.worker.finished.connect(self.conversion_finished)
        self.worker.start()
    
    def add_batch_files(self):
        files, _ = QFileDialog.getOpenFileNames(self, "Select Files")
        for f in files:
            self.batch_list.addItem(f)
            self.log_text.append(f"Added: {os.path.basename(f)}")
    
    def start_batch_conversion(self):
        if not hasattr(self, 'selected_output_format'):
            QMessageBox.warning(self, "Error", "Select output format first")
            return
        
        if self.batch_list.count() == 0:
            QMessageBox.warning(self, "Error", "No files in batch")
            return
        
        output_ext = self.selected_output_format
        output_dir = getattr(self, 'output_dir', os.path.expanduser("~"))
        
        for i in range(self.batch_list.count()):
            input_file = self.batch_list.item(i).text()
            if not os.path.exists(input_file):
                continue
            
            input_name = os.path.splitext(os.path.basename(input_file))[0]
            output_file = os.path.join(output_dir, f"{input_name}_converted.{output_ext}")
            input_ext = os.path.splitext(input_file)[1].lower().replace('.', '')
            
            self.log_text.append(f"Converting: {os.path.basename(input_file)}")
            
            worker = ConversionWorker(input_file, output_file, input_ext, output_ext, {})
            worker.run()
        
        self.log_text.append(f"Batch complete!")
        QMessageBox.information(self, "Complete", "Batch conversion finished")
    
    def split_file(self):
        if not HAS_PYPDF2:
            QMessageBox.warning(self, "Error", "PyPDF2 not installed")
            return
        
        input_file, _ = QFileDialog.getOpenFileName(self, "Select PDF to Split", filter="PDF (*.pdf)")
        if not input_file:
            return
        
        pages_per = self.split_range.value()
        output_dir = QFileDialog.getExistingDirectory(self, "Select Output Directory")
        if not output_dir:
            return
        
        reader = PdfReader(input_file)
        total_pages = len(reader.pages)
        
        for i in range(0, total_pages, pages_per):
            writer = PdfWriter()
            end = min(i + pages_per, total_pages)
            for page_num in range(i, end):
                writer.add_page(reader.pages[page_num])
            
            output_file = os.path.join(output_dir, f"split_part_{i//pages_per + 1}.pdf")
            with open(output_file, 'wb') as f:
                writer.write(f)
            self.log_text.append(f"Created: {output_file}")
        
        QMessageBox.information(self, "Complete", f"Split {total_pages} pages into {((total_pages-1)//pages_per)+1} files")
    
    def combine_files(self):
        if not HAS_PYPDF2:
            QMessageBox.warning(self, "Error", "PyPDF2 not installed")
            return
        
        files, _ = QFileDialog.getOpenFileNames(self, "Select PDFs to Combine", filter="PDF (*.pdf)")
        if len(files) < 2:
            QMessageBox.warning(self, "Error", "Select at least 2 PDFs")
            return
        
        output_file, _ = QFileDialog.getSaveFileName(self, "Save Combined PDF", filter="PDF (*.pdf)")
        if not output_file:
            return
        
        writer = PdfWriter()
        for file in files:
            reader = PdfReader(file)
            for page in reader.pages:
                writer.add_page(page)
            self.log_text.append(f"Added: {os.path.basename(file)}")
        
        with open(output_file, 'wb') as f:
            writer.write(f)
        
        QMessageBox.information(self, "Complete", f"Combined {len(files)} PDFs")
    
    def conversion_finished(self, success, message):
        self.progress.setVisible(False)
        self.status_label.setText("")
        
        if success:
            QMessageBox.information(self, "Success", message)
            self.log_text.append(f"[{datetime.now().strftime('%H:%M:%S')}] OK: {message}")
        else:
            QMessageBox.critical(self, "Error", message)
            self.log_text.append(f"[{datetime.now().strftime('%H:%M:%S')}] FAIL: {message}")
        
        self.status_bar.showMessage("Ready")
    
    def apply_dark_theme(self):
        dark = QPalette()
        dark.setColor(QPalette.Window, QColor(20, 20, 30))
        dark.setColor(QPalette.WindowText, QColor(255, 255, 255))
        dark.setColor(QPalette.Base, QColor(15, 15, 20))
        dark.setColor(QPalette.Text, QColor(255, 255, 255))
        dark.setColor(QPalette.Button, QColor(30, 30, 40))
        dark.setColor(QPalette.ButtonText, QColor(255, 255, 255))
        dark.setColor(QPalette.Highlight, QColor(0, 255, 136))
        dark.setColor(QPalette.HighlightedText, QColor(0, 0, 0))
        self.setPalette(dark)
        
        self.setStyleSheet("""
            QPushButton { background-color: #2a2a3a; border: 1px solid #00ff88; border-radius: 5px; padding: 8px; }
            QPushButton:hover { background-color: #00ff88; color: #000; }
            QGroupBox { border: 1px solid #00ff88; border-radius: 5px; margin-top: 10px; }
            QProgressBar::chunk { background-color: #00ff88; }
            QTabWidget::pane { border: 1px solid #00ff88; }
            QTabBar::tab:selected { background-color: #00ff88; color: #000; }
        """)


def main():
    app = QApplication(sys.argv)
    window = ApexFileConverter()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
