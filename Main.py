import sys
import os
import uuid
import hashlib
import pandas as pd
import json
from io import BytesIO
from PIL import Image
import PyPDF2
import pdfkit
import ffmpeg
from docx import Document
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QPushButton,
    QFileDialog, QComboBox, QTableWidget, QTableWidgetItem, QTabWidget, QLabel,
    QLineEdit, QMessageBox, QGridLayout, QProgressDialog, QStyle, QFrame
)
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtGui import QFont, QIcon, QPixmap, QImage
import threading
from queue import Queue


class FileConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("File Format Converter")
        self.setGeometry(100, 100, 1000, 800)
        self.upload_folder = os.path.expanduser("~/FileConverter")
        os.makedirs(self.upload_folder, exist_ok=True)
        self.result_queue = Queue()
        self.init_ui()
        self.check_license()

    def check_license(self):
        license_file = os.path.join(self.upload_folder, "license.key")
        if not os.path.exists(license_file):
            self.show_license_dialog()
        else:
            with open(license_file, "r") as f:
                key = f.read().strip()
            if not self.validate_license(key):
                self.show_license_dialog()

    def validate_license(self, key):
        expected_hash = hashlib.sha256("normal_version_key".encode()).hexdigest()
        return hashlib.sha256(key.encode()).hexdigest() == expected_hash

    def show_license_dialog(self):
        dialog = QMainWindow(self)
        dialog.setWindowTitle("License Activation")
        dialog.setGeometry(200, 200, 400, 250)
        dialog.setStyleSheet("""
            QMainWindow {
                background-color: #ffffff;
                border-radius: 10px;
            }
        """)
        layout = QVBoxLayout()
        container = QFrame()
        container.setStyleSheet("background-color: #ffffff; border-radius: 8px; padding: 20px;")

        label = QLabel("Enter your license key:")
        label.setFont(QFont("Segoe UI", 12))
        key_input = QLineEdit()
        key_input.setPlaceholderText("XXXX-XXXX-XXXX-XXXX")
        key_input.setFont(QFont("Segoe UI", 11))
        submit_btn = QPushButton("Activate License")
        submit_btn.setFont(QFont("Segoe UI", 11))
        submit_btn.setIcon(self.style().standardIcon(QStyle.SP_DialogApplyButton))
        submit_btn.clicked.connect(lambda: self.activate_license(key_input.text(), dialog))

        layout.addWidget(label)
        layout.addWidget(key_input)
        layout.addWidget(submit_btn)
        layout.addStretch()
        container.setLayout(layout)
        dialog.setCentralWidget(container)
        dialog.show()

    def activate_license(self, key, dialog):
        if self.validate_license(key):
            with open(os.path.join(self.upload_folder, "license.key"), "w") as f:
                f.write(key)
            QMessageBox.information(self, "Success", "License activated successfully!")
            dialog.close()
        else:
            QMessageBox.critical(self, "Error", "Invalid license key!")

    def init_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(15)

        # Header
        header = QLabel("File Format Converter")
        header.setFont(QFont("Segoe UI", 20, QFont.Bold))
        header.setAlignment(Qt.AlignCenter)
        header.setStyleSheet("color: #2c3e50; margin-bottom: 10px;")
        main_layout.addWidget(header)

        # Tabs
        tabs = QTabWidget()
        tabs.setFont(QFont("Segoe UI", 11))
        tabs.addTab(self.create_document_tab(), "Documents")
        tabs.addTab(self.create_audio_tab(), "Audio")
        tabs.addTab(self.create_video_tab(), "Video")
        tabs.addTab(self.create_image_tab(), "Images")
        tabs.addTab(self.create_url_to_pdf_tab(), "URL to PDF")
        main_layout.addWidget(tabs)

        # Status Bar
        self.statusBar().setStyleSheet("background-color: #f1f3f5; color: #2c3e50; padding: 5px;")
        self.statusBar().showMessage("Ready")

        # Modern Styling
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f1f3f5;
            }
            QTabWidget::pane {
                border: none;
                background-color: #ffffff;
                border-radius: 12px;
                padding: 10px;
            }
            QTabBar::tab {
                background: #e9ecef;
                color: #2c3e50;
                padding: 12px 24px;
                margin-right: 4px;
                border-radius: 8px;
                font-weight: 500;
            }
            QTabBar::tab:selected {
                background: #007bff;
                color: #ffffff;
                font-weight: 600;
            }
            QPushButton {
                background-color: #007bff;
                color: white;
                border-radius: 8px;
                padding: 10px 20px;
                font-size: 13px;
                font-weight: 500;
                border: none;
            }
            QPushButton:hover {
                background-color: #0056b3;
            }
            QComboBox {
                border: 1px solid #ced4da;
                border-radius: 8px;
                padding: 8px;
                background-color: #ffffff;
                font-size: 13px;
            }
            QComboBox::drop-down {
                border: none;
                width: 30px;
            }
            QLineEdit {
                border: 1px solid #ced4da;
                border-radius: 8px;
                padding: 8px;
                font-size: 13px;
                background-color: #ffffff;
            }
            QTableWidget {
                border: none;
                border-radius: 8px;
                background-color: #ffffff;
                gridline-color: #e9ecef;
            }
            QTableWidget::item {
                padding: 8px;
            }
            QLabel {
                font-size: 13px;
                color: #2c3e50;
            }
            QProgressDialog {
                border-radius: 8px;
            }
        """)

    def create_document_tab(self):
        tab = QWidget()
        layout = QGridLayout()
        layout.setSpacing(12)

        self.doc_file_btn = QPushButton("Select Document")
        self.doc_file_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogStart))
        self.doc_file_btn.clicked.connect(self.select_doc_file)

        self.doc_format_combo = QComboBox()
        self.doc_format_combo.addItems(["CSV", "JSON", "PDF", "XLSX", "TXT"])

        self.doc_preview_table = QTableWidget()
        self.doc_preview_table.setRowCount(5)
        self.doc_preview_table.setStyleSheet("QHeaderView::section { background-color: #e9ecef; }")

        self.doc_convert_btn = QPushButton("Convert Document")
        self.doc_convert_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogContentsView))
        self.doc_convert_btn.clicked.connect(self.convert_document)

        layout.addWidget(QLabel("Select document file:"), 0, 0)
        layout.addWidget(self.doc_file_btn, 0, 1)
        layout.addWidget(QLabel("Convert to:"), 1, 0)
        layout.addWidget(self.doc_format_combo, 1, 1)
        layout.addWidget(QLabel("Preview:"), 2, 0, 1, 2)
        layout.addWidget(self.doc_preview_table, 3, 0, 1, 2)
        layout.addWidget(self.doc_convert_btn, 4, 0, 1, 2, Qt.AlignRight)
        layout.setRowStretch(3, 1)
        tab.setLayout(layout)
        return tab

    def create_audio_tab(self):
        tab = QWidget()
        layout = QGridLayout()
        layout.setSpacing(12)

        self.audio_file_btn = QPushButton("Select Audio")
        self.audio_file_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogStart))
        self.audio_file_btn.clicked.connect(self.select_audio_file)

        self.audio_format_combo = QComboBox()
        self.audio_format_combo.addItems(["MP3", "WAV", "AAC", "FLAC"])

        self.audio_preview_table = QTableWidget()
        self.audio_preview_table.setRowCount(5)
        self.audio_preview_table.setStyleSheet("QHeaderView::section { background-color: #e9ecef; }")

        self.audio_convert_btn = QPushButton("Convert Audio")
        self.audio_convert_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogContentsView))
        self.audio_convert_btn.clicked.connect(self.convert_audio)

        layout.addWidget(QLabel("Select audio file:"), 0, 0)
        layout.addWidget(self.audio_file_btn, 0, 1)
        layout.addWidget(QLabel("Convert to:"), 1, 0)
        layout.addWidget(self.audio_format_combo, 1, 1)
        layout.addWidget(QLabel("Preview:"), 2, 0, 1, 2)
        layout.addWidget(self.audio_preview_table, 3, 0, 1, 2)
        layout.addWidget(self.audio_convert_btn, 4, 0, 1, 2, Qt.AlignRight)
        layout.setRowStretch(3, 1)
        tab.setLayout(layout)
        return tab

    def create_video_tab(self):
        tab = QWidget()
        layout = QGridLayout()
        layout.setSpacing(12)

        self.video_file_btn = QPushButton("Select Video")
        self.video_file_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogStart))
        self.video_file_btn.clicked.connect(self.select_video_file)

        self.video_format_combo = QComboBox()
        self.video_format_combo.addItems(["MP4", "AVI", "MOV"])

        self.video_preview_table = QTableWidget()
        self.video_preview_table.setRowCount(5)
        self.video_preview_table.setStyleSheet("QHeaderView::section { background-color: #e9ecef; }")

        self.video_convert_btn = QPushButton("Convert Video")
        self.video_convert_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogContentsView))
        self.video_convert_btn.clicked.connect(self.convert_video)

        layout.addWidget(QLabel("Select video file:"), 0, 0)
        layout.addWidget(self.video_file_btn, 0, 1)
        layout.addWidget(QLabel("Convert to:"), 1, 0)
        layout.addWidget(self.video_format_combo, 1, 1)
        layout.addWidget(QLabel("Preview:"), 2, 0, 1, 2)
        layout.addWidget(self.video_preview_table, 3, 0, 1, 2)
        layout.addWidget(self.video_convert_btn, 4, 0, 1, 2, Qt.AlignRight)
        layout.setRowStretch(3, 1)
        tab.setLayout(layout)
        return tab

    def create_image_tab(self):
        tab = QWidget()
        layout = QGridLayout()
        layout.setSpacing(12)

        self.image_file_btn = QPushButton("Select Image")
        self.image_file_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogStart))
        self.image_file_btn.clicked.connect(self.select_image_file)

        self.image_format_combo = QComboBox()
        self.image_format_combo.addItems(["JPG", "PNG", "BMP", "GIF"])

        self.image_preview_label = QLabel()
        self.image_preview_label.setAlignment(Qt.AlignCenter)
        self.image_preview_label.setMinimumHeight(200)
        self.image_preview_label.setStyleSheet(
            "border: 1px solid #ced4da; border-radius: 8px; background-color: #ffffff;")

        self.image_convert_btn = QPushButton("Convert Image")
        self.image_convert_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogContentsView))
        self.image_convert_btn.clicked.connect(self.convert_image)

        layout.addWidget(QLabel("Select image file:"), 0, 0)
        layout.addWidget(self.image_file_btn, 0, 1)
        layout.addWidget(QLabel("Convert to:"), 1, 0)
        layout.addWidget(self.image_format_combo, 1, 1)
        layout.addWidget(QLabel("Preview:"), 2, 0, 1, 2)
        layout.addWidget(self.image_preview_label, 3, 0, 1, 2)
        layout.addWidget(self.image_convert_btn, 4, 0, 1, 2, Qt.AlignRight)
        layout.setRowStretch(3, 1)
        tab.setLayout(layout)
        return tab

    def create_url_to_pdf_tab(self):
        tab = QWidget()
        layout = QGridLayout()
        layout.setSpacing(12)

        self.url_input = QLineEdit()
        self.url_input.setPlaceholderText("Enter URL (e.g., https://example.com)")

        self.url_convert_btn = QPushButton("Convert to PDF")
        self.url_convert_btn.setIcon(self.style().standardIcon(QStyle.SP_FileDialogContentsView))
        self.url_convert_btn.clicked.connect(self.convert_url_to_pdf)

        layout.addWidget(QLabel("Enter URL:"), 0, 0)
        layout.addWidget(self.url_input, 0, 1)
        layout.addWidget(self.url_convert_btn, 1, 0, 1, 2, Qt.AlignRight)
        layout.setRowStretch(2, 1)
        tab.setLayout(layout)
        return tab

    def select_doc_file(self):
        file, _ = QFileDialog.getOpenFileName(self, "Select Document", "",
                                              "Documents (*.csv *.json *.txt *.pdf *.xlsx)")
        if file:
            self.doc_file_btn.setText(f"Selected: {os.path.basename(file)}")
            self.doc_file_path = file
            self.show_doc_preview(file)
            self.statusBar().showMessage(f"Selected: {os.path.basename(file)}")

    def select_audio_file(self):
        file, _ = QFileDialog.getOpenFileName(self, "Select Audio", "", "Audio (*.mp3 *.wav *.aac *.flac)")
        if file:
            self.audio_file_btn.setText(f"Selected: {os.path.basename(file)}")
            self.audio_file_path = file
            self.show_audio_preview(file)
            self.statusBar().showMessage(f"Selected: {os.path.basename(file)}")

    def select_video_file(self):
        file, _ = QFileDialog.getOpenFileName(self, "Select Video", "", "Video (*.mp4 *.avi *.mov)")
        if file:
            self.video_file_btn.setText(f"Selected: {os.path.basename(file)}")
            self.video_file_path = file
            self.show_video_preview(file)
            self.statusBar().showMessage(f"Selected: {os.path.basename(file)}")

    def select_image_file(self):
        file, _ = QFileDialog.getOpenFileName(self, "Select Image", "", "Images (*.jpg *.png *.bmp *.gif)")
        if file:
            self.image_file_btn.setText(f"Selected: {os.path.basename(file)}")
            self.image_file_path = file
            self.show_image_preview(file)
            self.statusBar().showMessage(f"Selected: {os.path.basename(file)}")

    def show_doc_preview(self, filepath):
        self.statusBar().showMessage("Generating preview...")
        try:
            ext = filepath.rsplit('.', 1)[1].lower()
            if ext == 'csv':
                df = pd.read_csv(filepath)
            elif ext == 'json':
                with open(filepath, 'r') as f:
                    data = json.load(f)
                df = pd.json_normalize(data)
            elif ext == 'txt':
                with open(filepath, 'r', encoding='utf-8') as f:
                    lines = f.readlines()
                df = pd.DataFrame(lines, columns=['Text'])
            elif ext == 'pdf':
                with open(filepath, 'rb') as f:
                    pdf = PyPDF2.PdfReader(f)
                    df = pd.DataFrame(
                        [[page.extract_text()[:100] + '...' if page.extract_text() else 'No text'] for page in
                         pdf.pages], columns=['Text'])
            elif ext == 'xlsx':
                df = pd.read_excel(filepath)
            else:
                raise ValueError("Unsupported file format")

            df = df.head(5).fillna('N/A')
            self.doc_preview_table.setRowCount(df.shape[0])
            self.doc_preview_table.setColumnCount(df.shape[1])
            self.doc_preview_table.setHorizontalHeaderLabels(df.columns)
            for i in range(df.shape[0]):
                for j in range(df.shape[1]):
                    self.doc_preview_table.setItem(i, j, QTableWidgetItem(str(df.iloc[i, j])))
            self.doc_preview_table.resizeColumnsToContents()
            self.statusBar().showMessage("Preview generated successfully")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to generate preview: {str(e)}")
            self.statusBar().showMessage(f"Error: {str(e)}")

    def show_audio_preview(self, filepath):
        self.statusBar().showMessage("Generating preview...")
        try:
            probe = ffmpeg.probe(filepath)
            data = [[k, v] for k, v in probe['format'].items() if k in ('duration', 'size', 'bit_rate', 'format_name')][
                   :5]
            df = pd.DataFrame(data, columns=['Property', 'Value'])
            self.audio_preview_table.setRowCount(df.shape[0])
            self.audio_preview_table.setColumnCount(df.shape[1])
            self.audio_preview_table.setHorizontalHeaderLabels(df.columns)
            for i in range(df.shape[0]):
                for j in range(df.shape[1]):
                    self.audio_preview_table.setItem(i, j, QTableWidgetItem(str(df.iloc[i, j])))
            self.audio_preview_table.resizeColumnsToContents()
            self.statusBar().showMessage("Preview generated successfully")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to generate preview: {str(e)}")
            self.statusBar().showMessage(f"Error: {str(e)}")

    def show_video_preview(self, filepath):
        self.statusBar().showMessage("Generating preview...")
        try:
            probe = ffmpeg.probe(filepath)
            data = [[k, v] for k, v in probe['format'].items() if k in ('duration', 'size', 'bit_rate', 'format_name')][
                   :5]
            df = pd.DataFrame(data, columns=['Property', 'Value'])
            self.video_preview_table.setRowCount(df.shape[0])
            self.video_preview_table.setColumnCount(df.shape[1])
            self.video_preview_table.setHorizontalHeaderLabels(df.columns)
            for i in range(df.shape[0]):
                for j in range(df.shape[1]):
                    self.video_preview_table.setItem(i, j, QTableWidgetItem(str(df.iloc[i, j])))
            self.video_preview_table.resizeColumnsToContents()
            self.statusBar().showMessage("Preview generated successfully")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to generate preview: {str(e)}")
            self.statusBar().showMessage(f"Error: {str(e)}")

    def show_image_preview(self, filepath):
        self.statusBar().showMessage("Generating preview...")
        try:
            img = Image.open(filepath)
            img.thumbnail((300, 200))
            qimage = QImage(img.size[0], img.size[1], QImage.Format_RGB888)
            for x in range(img.size[0]):
                for y in range(img.size[1]):
                    pixel = img.getpixel((x, y))
                    qimage.setPixel(x, y, qRgb(pixel[0], pixel[1], pixel[2]) if len(pixel) >= 3 else qRgb(pixel, pixel,
                                                                                                          pixel))
            pixmap = QPixmap.fromImage(qimage)
            self.image_preview_label.setPixmap(pixmap)

            data = [['Width', img.width], ['Height', img.height], ['Format', img.format]]
            self.statusBar().showMessage("Preview generated successfully")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to generate preview: {str(e)}")
            self.statusBar().showMessage(f"Error: {str(e)}")

    def convert_document(self):
        if not hasattr(self, 'doc_file_path'):
            QMessageBox.critical(self, "Error", "No file selected!")
            self.statusBar().showMessage("Error: No file selected")
            return
        output_format = self.doc_format_combo.currentText().lower()
        output_path, _ = QFileDialog.getSaveFileName(self, "Save Converted File", "", f"*.{output_format}")
        if not output_path:
            self.statusBar().showMessage("Conversion cancelled")
            return
        progress = QProgressDialog("Converting document...", "Cancel", 0, 100, self)
        progress.setWindowModality(Qt.WindowModal)
        progress.setValue(10)

        def conversion_task():
            try:
                ext = self.doc_file_path.rsplit('.', 1)[1].lower()
                if ext in ('csv', 'json', 'txt', 'pdf', 'xlsx'):
                    if ext == 'csv':
                        df = pd.read_csv(self.doc_file_path)
                    elif ext == 'json':
                        with open(self.doc_file_path, 'r') as f:
                            data = json.load(f)
                        df = pd.json_normalize(data)
                    elif ext == 'txt':
                        with open(self.doc_file_path, 'r', encoding='utf-8') as f:
                            lines = f.readlines()
                        df = pd.DataFrame(lines, columns=['Text'])
                    elif ext == 'pdf':
                        with open(self.doc_file_path, 'rb') as f:
                            pdf = PyPDF2.PdfReader(f)
                            df = pd.DataFrame(
                                [[page.extract_text() if page.extract_text() else 'No text'] for page in pdf.pages],
                                columns=['Text'])
                    elif ext == 'xlsx':
                        df = pd.read_excel(self.doc_file_path)

                    if output_format == 'csv':
                        df.to_csv(output_path, index=False)
                    elif output_format == 'json':
                        df.to_json(output_path, indent=4, orient='records')
                    elif output_format == 'xlsx':
                        df.to_excel(output_path, index=False)
                    elif output_format == 'txt':
                        with open(output_path, 'w', encoding='utf-8') as f:
                            f.write('\n'.join(df.iloc[:, 0].astype(str)))
                    elif output_format == 'pdf':
                        doc = Document()
                        for text in df['Text'].tolist():
                            doc.add_paragraph(str(text))
                        doc.save(output_path)

                    self.result_queue.put(("success", output_path))
                else:
                    raise ValueError("Unsupported file format")
            except Exception as e:
                self.result_queue.put(("error", str(e)))

        thread = threading.Thread(target=conversion_task)
        thread.start()

        def update_ui():
            if not thread.is_alive():
                result_type, result = self.result_queue.get()
                progress.setValue(100)
                if result_type == "success":
                    QMessageBox.information(self, "Success", f"File converted and saved to {result}")
                    self.statusBar().showMessage(f"Converted to {result}")
                else:
                    QMessageBox.critical(self, "Error", f"Conversion failed: {result}")
                    self.statusBar().showMessage(f"Error: {result}")
                progress.close()

        QTimer.singleShot(100, update_ui)

    def convert_audio(self):
        if not hasattr(self, 'audio_file_path'):
            QMessageBox.critical(self, "Error", "No file selected!")
            self.statusBar().showMessage("Error: No file selected")
            return
        output_format = self.audio_format_combo.currentText().lower()
        output_path, _ = QFileDialog.getSaveFileName(self, "Save Converted File", "", f"*.{output_format}")
        if not output_path:
            self.statusBar().showMessage("Conversion cancelled")
            return
        progress = QProgressDialog("Converting audio...", "Cancel", 0, 100, self)
        progress.setWindowModality(Qt.WindowModal)
        progress.setValue(10)

        def conversion_task():
            try:
                ext = self.audio_file_path.rsplit('.', 1)[1].lower()
                if ext in ('mp3', 'wav', 'aac', 'flac'):
                    file_output = BytesIO()
                    stream = ffmpeg.input(self.audio_file_path)
                    stream = ffmpeg.output(stream, file_output, format=output_format, acodec=output_format)
                    ffmpeg.run(stream, capture_stdout=True, capture_stderr=True)
                    file_output.seek(0)
                    with open(output_path, 'wb') as f:
                        f.write(file_output.getvalue())
                    self.result_queue.put(("success", output_path))
                else:
                    raise ValueError("Unsupported file format")
            except Exception as e:
                self.result_queue.put(("error", str(e)))

        thread = threading.Thread(target=conversion_task)
        thread.start()

        def update_ui():
            if not thread.is_alive():
                result_type, result = self.result_queue.get()
                progress.setValue(100)
                if result_type == "success":
                    QMessageBox.information(self, "Success", f"File converted and saved to {result}")
                    self.statusBar().showMessage(f"Converted to {result}")
                else:
                    QMessageBox.critical(self, "Error", f"Conversion failed: {result}")
                    self.statusBar().showMessage(f"Error: {result}")
                progress.close()

        QTimer.singleShot(100, update_ui)

    def convert_video(self):
        if not hasattr(self, 'video_file_path'):
            QMessageBox.critical(self, "Error", "No file selected!")
            self.statusBar().showMessage("Error: No file selected")
            return
        output_format = self.video_format_combo.currentText().lower()
        output_path, _ = QFileDialog.getSaveFileName(self, "Save Converted File", "", f"*.{output_format}")
        if not output_path:
            self.statusBar().showMessage("Conversion cancelled")
            return
        progress = QProgressDialog("Converting video...", "Cancel", 0, 100, self)
        progress.setWindowModality(Qt.WindowModal)
        progress.setValue(10)

        def conversion_task():
            try:
                ext = self.video_file_path.rsplit('.', 1)[1].lower()
                if ext in ('mp4', 'avi', 'mov'):
                    file_output = BytesIO()
                    stream = ffmpeg.input(self.video_file_path)
                    stream = ffmpeg.output(stream, file_output, format=output_format, vcodec='libx264', acodec='aac')
                    ffmpeg.run(stream, capture_stdout=True, capture_stderr=True)
                    file_output.seek(0)
                    with open(output_path, 'wb') as f:
                        f.write(file_output.getvalue())
                    self.result_queue.put(("success", output_path))
                else:
                    raise ValueError("Unsupported file format")
            except Exception as e:
                self.result_queue.put(("error", str(e)))

        thread = threading.Thread(target=conversion_task)
        thread.start()

        def update_ui():
            if not thread.is_alive():
                result_type, result = self.result_queue.get()
                progress.setValue(100)
                if result_type == "success":
                    QMessageBox.information(self, "Success", f"File converted and saved to {result}")
                    self.statusBar().showMessage(f"Converted to {result}")
                else:
                    QMessageBox.critical(self, "Error", f"Conversion failed: {result}")
                    self.statusBar().showMessage(f"Error: {result}")
                progress.close()

        QTimer.singleShot(100, update_ui)

    def convert_image(self):
        if not hasattr(self, 'image_file_path'):
            QMessageBox.critical(self, "Error", "No file selected!")
            self.statusBar().showMessage("Error: No file selected")
            return
        output_format = self.image_format_combo.currentText().lower()
        output_path, _ = QFileDialog.getSaveFileName(self, "Save Converted File", "", f"*.{output_format}")
        if not output_path:
            self.statusBar().showMessage("Conversion cancelled")
            return
        progress = QProgressDialog("Converting image...", "Cancel", 0, 100, self)
        progress.setWindowModality(Qt.WindowModal)
        progress.setValue(10)

        def conversion_task():
            try:
                ext = self.image_file_path.rsplit('.', 1)[1].lower()
                if ext in ('jpg', 'png', 'bmp', 'gif'):
                    img = Image.open(self.image_file_path)
                    img.save(output_path, format=output_format.upper())
                    self.result_queue.put(("success", output_path))
                else:
                    raise ValueError("Unsupported file format")
            except Exception as e:
                self.result_queue.put(("error", str(e)))

        thread = threading.Thread(target=conversion_task)
        thread.start()

        def update_ui():
            if not thread.is_alive():
                result_type, result = self.result_queue.get()
                progress.setValue(100)
                if result_type == "success":
                    QMessageBox.information(self, "Success", f"File converted and saved to {result}")
                    self.statusBar().showMessage(f"Converted to {result}")
                else:
                    QMessageBox.critical(self, "Error", f"Conversion failed: {result}")
                    self.statusBar().showMessage(f"Error: {result}")
                progress.close()

        QTimer.singleShot(100, update_ui)

    def convert_url_to_pdf(self):
        url = self.url_input.text()
        if not url:
            QMessageBox.critical(self, "Error", "No URL provided!")
            self.statusBar().showMessage("Error: No URL provided")
            return
        output_path, _ = QFileDialog.getSaveFileName(self, "Save PDF", "", "*.pdf")
        if not output_path:
            self.statusBar().showMessage("Conversion cancelled")
            return
        progress = QProgressDialog("Converting URL to PDF...", "Cancel", 0, 100, self)
        progress.setWindowModality(Qt.WindowModal)
        progress.setValue(10)

        def conversion_task():
            try:
                import platform
                wkhtmltopdf_path = None
                if platform.system() == "Windows":
                    wkhtmltopdf_path = r"C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe"
                elif platform.system() == "Linux":
                    wkhtmltopdf_path = "/usr/local/bin/wkhtmltopdf"
                elif platform.system() == "Darwin":
                    wkhtmltopdf_path = "/usr/local/bin/wkhtmltopdf"

                if wkhtmltopdf_path and os.path.exists(wkhtmltopdf_path):
                    config = pdfkit.configuration(wkhtmltopdf=wkhtmltopdf_path)
                    pdfkit.from_url(url, output_path, configuration=config)
                    self.result_queue.put(("success", output_path))
                else:
                    raise Exception("wkhtmltopdf not found")
            except Exception as e:
                self.result_queue.put(("error", str(e)))

        thread = threading.Thread(target=conversion_task)
        thread.start()

        def update_ui():
            if not thread.is_alive():
                result_type, result = self.result_queue.get()
                progress.setValue(100)
                if result_type == "success":
                    QMessageBox.information(self, "Success", f"URL converted and saved to {result}")
                    self.statusBar().showMessage(f"Converted to {result}")
                else:
                    if "wkhtmltopdf" in result.lower():
                        QMessageBox.critical(self, "Error",
                                             "wkhtmltopdf not found. Please install it from https://wkhtmltopdf.org/downloads.html")
                    else:
                        QMessageBox.critical(self, "Error", f"URL to PDF conversion failed: {result}")
                    self.statusBar().showMessage(f"Error: {result}")
                progress.close()

        QTimer.singleShot(100, update_ui)


if __name__ == '__main__':
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = FileConverterApp()
    window.show()
    sys.exit(app.exec_())