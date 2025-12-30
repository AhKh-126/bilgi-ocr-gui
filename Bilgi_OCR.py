import sys
import os
import logging
import pandas as pd
from PyQt5.QtWidgets import (
    QApplication, QScrollArea, QMainWindow, QWidget, QLabel, QVBoxLayout, QHBoxLayout,
    QPushButton, QTextEdit, QComboBox, QFileDialog, QMessageBox, QDialog, QFrame, QLineEdit
)
from PyQt5.QtGui import QPixmap, QImage, QPainter, QPen
from PyQt5.QtCore import Qt, QRect, pyqtSignal, QThread, QSettings
from google.cloud import documentai_v1beta3 as documentai
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from docx import Document


# Set up Google Cloud credentials (initial value, can be selected by the user in the GUI)
os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = "/path/to/your/credentials.json" 

# Google Cloud project details
project_id = "623646413444"
location = "us"
processor_id = "4ca0035534a706be"


class LanguageSelectionWindow(QDialog):
    def __init__(self):
        super().__init__()
        self.selected_language = None
        self.initUI()

    def initUI(self):
        self.setWindowTitle('Select Language / Dil Seçimi')
        self.setGeometry(100, 100, 300, 150)

        layout = QVBoxLayout()

        english_button = QPushButton('English', self)
        english_button.clicked.connect(self.set_english)
        layout.addWidget(english_button)

        turkish_button = QPushButton('Türkçe', self)
        turkish_button.clicked.connect(self.set_turkish)
        layout.addWidget(turkish_button)

        self.setLayout(layout)

    def set_english(self):
        self.selected_language = 'English'
        self.accept()

    def set_turkish(self):
        self.selected_language = 'Turkish'
        self.accept()


class MainApp(QMainWindow):
    def __init__(self, language):
        super().__init__()
        self.language = language
        self.excel_save_path = None  # Initialize the excel save path
        self.cropped_image_save_path = None  # Initialize the cropped image save path
        self.json_save_path = None  # Initialize the JSON path
        self.image_path = None  # Initialize the image path

        # Initialize the DatabasePathWindow early
        self.db_path_window = DatabasePathWindow(self)

        self.initUI()
        self.load_settings()  # Load settings at startup

        # Set the environment variable for Google credentials
        if self.json_save_path:
            os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = self.json_save_path

    def initUI(self):
        self.setWindowTitle('Bilgi OCR Home' if self.language == 'English' else 'Bilgi OCR Ana Ekran')
        self.setGeometry(100, 100, 500, 400)

        widget = QWidget()
        main_layout = QVBoxLayout()

        # Create the top layout for the Database Path and Read Me buttons
        top_layout = QHBoxLayout()

        # Create the Database Path button
        button_style = """
            QPushButton {
                background-color: #4b4b4b;
                color: white;
                border-radius: 10px;
                padding: 10px;
                font-size: 14px;
            }
            QPushButton:hover {
                background-color: #5e5e5e;
            }
            QPushButton:pressed {
                background-color: #3e3e3e;
            }
        """

        db_path_button = QPushButton('Database Paths' if self.language == 'English' else 'Veritabanı Yolları', self)
        db_path_button.clicked.connect(self.open_database_path_window)
        db_path_button.setFixedSize(130, 40)
        db_path_button.setStyleSheet(button_style)

        # Create the Read Me button
        read_me_button = QPushButton('Read Me' if self.language == 'English' else 'Yardım', self)
        read_me_button.clicked.connect(self.show_read_me)
        read_me_button.setFixedSize(80, 40)
        read_me_button.setStyleSheet(button_style)

        # Add the buttons to the top layout
        top_layout.addWidget(db_path_button, alignment=Qt.AlignLeft)
        top_layout.addStretch()  # Spacer to push the Read Me button to the right
        top_layout.addWidget(read_me_button, alignment=Qt.AlignRight)

        # Add the top layout to the main layout
        main_layout.addLayout(top_layout)

        # Create the image label here
        self.image_label = QLabel(self)
        self.image_label.setAlignment(Qt.AlignCenter)  # Optional: center the image in the label

        # Create the buttons layout for the center buttons
        buttons_layout = QVBoxLayout()
        buttons_layout.setContentsMargins(30, 30, 30, 65)
        buttons_layout.setSpacing(20)

        # OCR Button
        ocr_button = QPushButton('OCR', self)
        ocr_button.clicked.connect(self.open_ocr_tool)
        ocr_button.setFixedSize(150, 40)
        ocr_button.setStyleSheet(button_style)
        buttons_layout.addWidget(ocr_button)

        # Cropping Tool Button
        cropping_tool_button = QPushButton('Cropping Tool' if self.language == 'English' else 'Kırpma Aracı', self)
        cropping_tool_button.clicked.connect(self.open_cropping_tool)
        cropping_tool_button.setFixedSize(150, 40)
        cropping_tool_button.setStyleSheet(button_style)
        buttons_layout.addWidget(cropping_tool_button)

        # Data Analysis Button
        data_analysis_button = QPushButton('Data Analysis' if self.language == 'English' else 'Veri Analizi', self)
        data_analysis_button.clicked.connect(self.open_data_analysis_window)
        data_analysis_button.setFixedSize(150, 40)
        data_analysis_button.setStyleSheet(button_style)
        buttons_layout.addWidget(data_analysis_button)

        # Add the buttons layout to a widget and center it in the main layout
        buttons_widget = QWidget(self)
        buttons_widget.setLayout(buttons_layout)
        main_layout.addWidget(buttons_widget, alignment=Qt.AlignCenter)

        # Add the image label to the main layout below the buttons
        main_layout.addWidget(self.image_label, alignment=Qt.AlignCenter)

        # Set the main layout to the central widget
        widget.setLayout(main_layout)
        self.setCentralWidget(widget)

    def show_read_me(self):
        if self.language == 'English':
            text = (
                "This GUI allows you to:\n"
                "1. Set paths for saving OCR and cropped image files.\n"
                "2. Use the OCR tool to extract text from images and save it in various formats.\n"
                "3. Crop images before processing them with OCR.\n"
                "4. Check the text after in the text window after OCR and correct any mistakes.\n"
                "5. Analyze data using the Data Analysis tool (coming soon).\n\n"
                "Make sure to set the paths in 'Database Paths' before using the tools.\n"
                "1. The .json file will be found in Bilgi OCR -> program files.\n"
                "2. Choose the path for OCR and cropped images folders in the Database.\n\n"
                "For saving:\n"
                "1. The cropped images and OCR extracted text will be saved automatically in the database folder chosen.\n"
                "2. In the cropping tool, you can enter a name for the cropped image in the 'Name' text box. If the text box is left blank, the image will be saved with the default name 'Cropped_Image' and thus replaced everytime a new image is cropped.\n"
                "3. In the OCR tool, The Document name creates a folder in the chosen folder with the chosen name.\n"
                "4. The header name will create a folder inside the 'Document name' with the written name.\n"
                "5. Lastly, the Year and month will save the extracted file in the following format (Month Year.xlsx).\n\n"
                "Have a nice day!"
            )
        else:
            text = (
                "Bu GUI size şunları yapmanıza olanak tanır:\n"
                "1. OCR ve kırpılmış görüntü dosyalarını kaydetme yollarını ayarlayın.\n"
                "2. OCR aracını kullanarak görüntülerden metin çıkarın ve çeşitli formatlarda kaydedin.\n"
                "3. OCR işleminden önce görüntüleri kırpın.\n"
                "4. OCR işleminden sonra metni kontrol edin ve metin penceresindeki hataları düzeltin.\n"
                "5. Veri Analizi aracı ile verileri analiz edin (yakında).\n\n"
                "Araçları kullanmadan önce 'Veritabanı Yolları'nda yolları ayarladığınızdan emin olun.\n"
                "1. .json dosyası Bilgi OCR -> program files içinde bulunacaktır.\n"
                "2. Veritabanında OCR ve kırpılmış görüntü klasörlerinin yolunu seçin.\n\n"
                "Kaydetme:\n"
                "1. Kırpılmış görüntüler ve OCR ile çıkarılan metin seçilen veritabanında otomatik olarak kaydedilecektir, ayrıca bir kopya kaydetme seçeneği mevcuttur.\n"
                "2. Kırpma aracında, kırpılmış görüntü için 'Adı' metin kutusuna bir ad girebilirsiniz. Metin kutusu boş bırakılırsa, görüntü varsayılan isim 'Cropped_Image' ile kaydedilecek ve her yeni görüntü kırpıldığında bu isimle değiştirilecektir.\n"
                "3. OCR aracında, Belge adı seçilen klasörde seçilen adla bir klasör oluşturur.\n"
                "4. Başlık adı, 'Belge adı'nın içinde yazılı adla bir klasör oluşturur.\n"
                "5. Son olarak, Yıl ve ay çıkarılan dosyayı şu formatta kaydeder: (Ay Yıl.xlsx).\n\n"
                "İyi günler dileriz!"
            )
        QMessageBox.information(self, "Read Me" if self.language == 'English' else "Yardım", text)

    def load_settings(self):
        settings = QSettings('BilgiOCR', 'MainApp')
        self.excel_save_path = settings.value('excel_save_path', type=str)
        self.cropped_image_save_path = settings.value('cropped_image_save_path', type=str)
        self.json_save_path = settings.value('json_save_path', type=str)

        # Set the Google JSON path environment variable
        if self.json_save_path:
            os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = self.json_save_path
        
        if self.db_path_window:
            self.db_path_window.load_paths()

    def save_settings(self):
        settings = QSettings('BilgiOCR', 'MainApp')
        settings.setValue('excel_save_path', self.excel_save_path)
        settings.setValue('cropped_image_save_path', self.cropped_image_save_path)
        settings.setValue('json_save_path', self.json_save_path)

    def closeEvent(self, event):
        self.save_settings()  # Save settings when the application closes
        event.accept()

    def open_ocr_tool(self):
        if not self.excel_save_path or not self.cropped_image_save_path:
            QMessageBox.critical(self, "Error" if self.language == 'English' else "Hata",
                                 "Please set the OCR and Cropped Image paths first." if self.language == 'English' else "Lütfen önce OCR ve Kırpılmış Görüntü yollarını ayarlayın.")
            return
        self.hide()
        self.ocr_window = OCRApp(self.excel_save_path, self.cropped_image_save_path, self.language, self)
        self.ocr_window.show()
        self.ocr_window.finished.connect(self.show)

    def display_image(self, image_path):
        pixmap = QPixmap(image_path)
        self.image_label.setPixmap(pixmap)
        self.image_label.setScaledContents(True)
        self.image_path = image_path

    def open_cropping_tool(self):
        # Only open the cropping tool and save the cropped image
        self.cropping_window = CroppingTool(image_path=self.image_path, cropped_image_save_path=self.cropped_image_save_path, language=self.language, parent=self, return_to_ocr=False)
        self.cropping_window.exec_()

        # Get the cropped image path if available
        cropped_image_path = self.cropping_window.get_cropped_image_path()
        if cropped_image_path:
            # Just save the image, don't do anything else
            QMessageBox.information(self, 'Success', f'Cropped image saved at {cropped_image_path}')

    def open_data_analysis_window(self):
        self.hide()
        data_analysis_window = QDialog(self)
        data_analysis_window.setWindowTitle("Data Analysis" if self.language == 'English' else "Veri Analizi")
        data_analysis_window.setGeometry(100, 100, 600, 400)
        layout = QVBoxLayout()
        label = QLabel("Data Analysis Coming Soon" if self.language == 'English' else "Veri Analizi Yakında", data_analysis_window)
        layout.addWidget(label)
        data_analysis_window.setLayout(layout)
        data_analysis_window.exec_()
        self.show()

    def open_database_path_window(self):
        if not self.db_path_window:
            self.db_path_window = DatabasePathWindow(self)
        self.db_path_window.exec_()


class DatabasePathWindow(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.language = parent.language
        self.setWindowTitle('Set Paths' if self.language == 'English' else 'Yolları Ayarlayın')
        self.setGeometry(150, 150, 600, 300)

        layout = QVBoxLayout()

        # Google JSON Path Layout
        json_layout = QHBoxLayout()
        self.json_path_edit = QLineEdit(self)
        self.json_path_edit.setPlaceholderText("Google JSON Path" if self.language == 'English' else "Google JSON Yolu")
        self.json_path_edit.setReadOnly(True)
        self.json_browse_button = QPushButton("Browse" if self.language == 'English' else "Gözat", self)
        self.json_browse_button.clicked.connect(self.set_json_path)
        self.json_status_label = QLabel(self)
        json_layout.addWidget(self.json_path_edit)
        json_layout.addWidget(self.json_browse_button)
        json_layout.addWidget(self.json_status_label, alignment=Qt.AlignRight)
        layout.addLayout(json_layout)

        # OCR Files Save Path Layout
        excel_layout = QHBoxLayout()
        self.excel_path_edit = QLineEdit(self)
        self.excel_path_edit.setPlaceholderText("OCR Files Save Path" if self.language == 'English' else "OCR Dosyaları Kayıt Yolu")
        self.excel_path_edit.setReadOnly(True)
        self.excel_browse_button = QPushButton("Browse" if self.language == 'English' else "Gözat", self)
        self.excel_browse_button.clicked.connect(self.set_excel_path)
        self.excel_status_label = QLabel(self)
        excel_layout.addWidget(self.excel_path_edit)
        excel_layout.addWidget(self.excel_browse_button)
        excel_layout.addWidget(self.excel_status_label, alignment=Qt.AlignRight)
        layout.addLayout(excel_layout)

        # Cropped Images Save Path Layout
        cropped_image_layout = QHBoxLayout()
        self.cropped_image_path_edit = QLineEdit(self)
        self.cropped_image_path_edit.setPlaceholderText("Cropped Images Save Path" if self.language == 'English' else "Kırpılmış Görüntüler Kayıt Yolu")
        self.cropped_image_path_edit.setReadOnly(True)
        self.cropped_image_browse_button = QPushButton("Browse" if self.language == 'English' else "Gözat", self)
        self.cropped_image_browse_button.clicked.connect(self.set_cropped_image_path)
        self.cropped_image_status_label = QLabel(self)
        cropped_image_layout.addWidget(self.cropped_image_path_edit)
        cropped_image_layout.addWidget(self.cropped_image_browse_button)
        cropped_image_layout.addWidget(self.cropped_image_status_label, alignment=Qt.AlignRight)
        layout.addLayout(cropped_image_layout)

        self.setLayout(layout)

        self.load_paths()  # Load paths when the window is opened

    def load_paths(self):
        # Load and display the JSON path
        if self.parent().json_save_path:
            self.json_path_edit.setText(self.parent().json_save_path)
            self.json_status_label.setText('✔️')
            self.json_status_label.setStyleSheet("font-size: 34px; color: green;")
        else:
            self.json_status_label.setText('❌')
            self.json_status_label.setStyleSheet("font-size: 24px; color: red;")

        # Load and display the Excel save path
        if self.parent().excel_save_path:
            self.excel_path_edit.setText(self.parent().excel_save_path)
            self.excel_status_label.setText('✔️')
            self.excel_status_label.setStyleSheet("font-size: 34px; color: green;")
        else:
            self.excel_status_label.setText('❌')
            self.excel_status_label.setStyleSheet("font-size: 24px; color: red;")

        # Load and display the Cropped Image save path
        if self.parent().cropped_image_save_path:
            self.cropped_image_path_edit.setText(self.parent().cropped_image_save_path)
            self.cropped_image_status_label.setText('✔️')
            self.cropped_image_status_label.setStyleSheet("font-size: 34px; color: green;")
        else:
            self.cropped_image_status_label.setText('❌')
            self.cropped_image_status_label.setStyleSheet("font-size: 24px; color: red;")

    def set_json_path(self):
        json_path, _ = QFileDialog.getOpenFileName(self, "Select Google JSON File" if self.language == 'English' else "Google JSON Dosyasını Seç", "", "JSON Files (*.json)")
        if json_path:
            os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = json_path
            self.parent().json_save_path = json_path  # Save the path to the parent
            self.json_path_edit.setText(json_path)
            self.json_status_label.setText('✔️')
            self.json_status_label.setStyleSheet("font-size: 34px; color: green;")
            QMessageBox.information(self, "Path Set" if self.language == 'English' else "Yol Ayarlandı", f"Google JSON path set to:\n{json_path}")

    def set_excel_path(self):
        excel_path = QFileDialog.getExistingDirectory(self, "Select Folder to Save OCR Files" if self.language == 'English' else "OCR Dosyalarını Kaydetmek İçin Klasör Seç")
        if excel_path:
            self.parent().excel_save_path = excel_path  # Save the path to the parent
            self.excel_path_edit.setText(excel_path)
            self.excel_status_label.setText('✔️')
            self.excel_status_label.setStyleSheet("font-size: 34px; color: green;")
            QMessageBox.information(self, "Path Set" if self.language == 'English' else "Yol Ayarlandı", f"OCR save path set to:\n{excel_path}")

    def set_cropped_image_path(self):
        cropped_image_path = QFileDialog.getExistingDirectory(self, "Select Folder to Save Cropped Images" if self.language == 'English' else "Kırpılmış Görüntüleri Kaydetmek İçin Klasör Seç")
        if cropped_image_path:
            self.parent().cropped_image_save_path = cropped_image_path  # Save the path to the parent
            self.cropped_image_path_edit.setText(cropped_image_path)
            self.cropped_image_status_label.setText('✔️')
            self.cropped_image_status_label.setStyleSheet("font-size: 34px; color: green;")
            QMessageBox.information(self, "Path Set" if self.language == 'English' else "Yol Ayarlandı", f"Cropped image save path set to:\n{cropped_image_path}")


class OCRApp(QDialog):
    def __init__(self, excel_save_path, cropped_image_save_path, language, parent=None):
        super().__init__(parent)
        self.excel_save_path = excel_save_path
        self.cropped_image_save_path = cropped_image_save_path
        self.language = language
        self.setWindowTitle('OCR Tool with Google AI' if self.language == 'English' else 'Google AI ile OCR Aracı')
        self.setGeometry(100, 100, 1000, 700)
        self.setMinimumSize(800, 600)
        self.image_path = None
        self.cropped_image_path = None  # Store the cropped image path
        self.initUI()

    def initUI(self):
        layout = QVBoxLayout()

        # Top Button Layout
        button_layout = QHBoxLayout()

        self.upload_button = QPushButton('Upload New Image' if self.language == 'English' else 'Yeni Resim Yükle', self)
        self.upload_button.clicked.connect(self.prompt_for_image)
        button_layout.addWidget(self.upload_button)

        self.home_button = QPushButton('Home' if self.language == 'English' else 'Ana Sayfa', self)
        self.home_button.clicked.connect(self.go_home)
        button_layout.addWidget(self.home_button)

        layout.addLayout(button_layout)

        # Main Content Layout
        content_layout = QHBoxLayout()

        self.image_label = QLabel(self)
        content_layout.addWidget(self.image_label)

        text_layout = QVBoxLayout()
        self.text_area = QTextEdit(self)
        text_layout.addWidget(self.text_area)

        self.doc_name_combo = QComboBox(self)
        self.doc_name_combo.setEditable(True)
        self.doc_name_combo.currentTextChanged.connect(self.update_header_list)
        text_layout.addWidget(QLabel("Document Name:" if self.language == 'English' else "Belge Adı:"))
        text_layout.addWidget(self.doc_name_combo)

        self.header_input = QComboBox(self)
        self.header_input.setEditable(True)
        text_layout.addWidget(QLabel("Header:" if self.language == 'English' else "Başlık:"))
        text_layout.addWidget(self.header_input)

        self.year_input = QLineEdit(self)
        text_layout.addWidget(QLabel("Year:" if self.language == 'English' else "Yıl:"))
        text_layout.addWidget(self.year_input)

        self.month_input = QLineEdit(self)
        text_layout.addWidget(QLabel("Month:" if self.language == 'English' else "Ay:"))
        text_layout.addWidget(self.month_input)

        self.save_format_combo = QComboBox(self)
        self.save_format_combo.addItem("Excel")
        self.save_format_combo.addItem("Word")
        self.save_format_combo.addItem("PDF")
        text_layout.addWidget(QLabel("Save as:" if self.language == 'English' else "Olarak kaydet:"))
        text_layout.addWidget(self.save_format_combo)

        self.btn_save_corrected_text = QPushButton('Save' if self.language == 'English' else 'Kaydet', self)
        self.btn_save_corrected_text.clicked.connect(self.save_corrected_text)
        text_layout.addWidget(self.btn_save_corrected_text)

        content_layout.addLayout(text_layout)
        layout.addLayout(content_layout)

        self.setLayout(layout)
        self.load_existing_document_names()  # Load existing document names

    def load_existing_document_names(self):
        """Load existing document names from the database folder into the combo box."""
        if os.path.exists(self.excel_save_path):
            for folder_name in os.listdir(self.excel_save_path):
                if os.path.isdir(os.path.join(self.excel_save_path, folder_name)):
                    self.doc_name_combo.addItem(folder_name)

    def update_header_list(self):
        document_name = self.doc_name_combo.currentText().strip()
        if document_name:
            # Create folder only if the user presses Enter or finishes typing
            document_name_input = self.doc_name_combo.lineEdit()
            if document_name_input and document_name_input.hasFocus():
                return
            
            document_path = os.path.join(self.excel_save_path, document_name)
            if not os.path.exists(document_path):
                os.makedirs(document_path)
            
            # Update the header list based on the folders in the document_name folder
            self.header_input.clear()
            self.header_input.addItem("New Header" if self.language == 'English' else "Yeni Başlık")
            for header_name in os.listdir(document_path):
                if os.path.isdir(os.path.join(document_path, header_name)):
                    self.header_input.addItem(header_name)

    def save_corrected_text(self):
        document_name = self.doc_name_combo.currentText().strip()
        header_name = self.header_input.currentText().strip()
        month = self.month_input.text().strip()
        year = self.year_input.text().strip()

        if not document_name or not month or not year:
            QMessageBox.critical(self, "Error" if self.language == 'English' else "Hata",
                                 "Document name, month, and year must be set." if self.language == 'English' else "Belge adı, ay ve yıl ayarlanmalıdır.")
            return

        # Create document and header folders if they don't exist
        document_path = os.path.join(self.excel_save_path, document_name)
        if not os.path.exists(document_path):
            os.makedirs(document_path)

        header_path = os.path.join(document_path, header_name)
        if not os.path.exists(header_path):
            os.makedirs(header_path)

        # Set the file name based on month and year
        file_name = f"{month} {year}"

        file_format = self.save_format_combo.currentText()
        if file_format == "Excel":
            auto_save_path = os.path.join(header_path, f"{file_name}.xlsx")
            self.save_to_excel(auto_save_path)
        elif file_format == "Word":
            auto_save_path = os.path.join(header_path, f"{file_name}.docx")
            self.save_to_word(auto_save_path)
        elif file_format == "PDF":
            auto_save_path = os.path.join(header_path, f"{file_name}.pdf")
            self.save_to_pdf(auto_save_path)

    def prompt_for_image(self):
        self.image_path, _ = QFileDialog.getOpenFileName(self, "Upload Image" if self.language == 'English' else "Resim Yükle", "", "Image files (*.jpg *.jpeg *.png *.bmp)")
        if self.image_path:
            self.display_image(self.image_path)
            self.ask_crop_or_process()

    def ask_crop_or_process(self):
        msg_box = QMessageBox(self)
        msg_box.setIcon(QMessageBox.Question)
        msg_box.setWindowTitle('Crop Image' if self.language == 'English' else 'Resmi Kırp')
        msg_box.setText('Do you want to crop the image?' if self.language == 'English' else 'Resmi kırpmak ister misiniz?')

        yes_button = msg_box.addButton('Yes' if self.language == 'English' else 'Evet', QMessageBox.YesRole)
        no_button = msg_box.addButton('No' if self.language == 'English' else 'Hayır', QMessageBox.NoRole)

        msg_box.setDefaultButton(no_button)
        reply = msg_box.exec_()

        if msg_box.clickedButton() == yes_button:
            self.open_cropping_tool()
        else:
            self.process_image(self.image_path)

    def open_cropping_tool(self):
        # Check if image_path exists, if not, initialize it as None
        if not hasattr(self, 'image_path'):
            self.image_path = None

        # Open the cropping tool with or without an initial image path
        self.cropping_window = CroppingTool(image_path=self.image_path, cropped_image_save_path=self.cropped_image_save_path, language=self.language, parent=self, return_to_ocr=True)
        
        # Execute the cropping tool
        self.cropping_window.exec_()
        
        # Get the cropped image path if available and proceed with it
        cropped_image_path = self.cropping_window.get_cropped_image_path()
        
        if cropped_image_path:
            self.display_image(cropped_image_path)
            self.process_image(cropped_image_path)

    def display_image(self, image_path):
        pixmap = QPixmap(image_path)

        # Calculate the dimensions that match the window size while maintaining the aspect ratio
        available_width = self.width() // 2  # Using 50% of the window width for the image
        available_height = int(self.height() * 0.85)  # Using 85% of the window height for the image
        
        # Scale the pixmap to fit within the available space while maintaining the aspect ratio
        scaled_pixmap = pixmap.scaled(available_width, available_height, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        
        # Set the QLabel to the scaled pixmap size
        self.image_label.setPixmap(scaled_pixmap)
        self.image_label.setFixedSize(scaled_pixmap.size())

        # Set the image path
        self.image_path = image_path

    def process_image(self, image_path):
        try:
            document = process_document_with_document_ai(project_id, location, processor_id, image_path)
            if document:
                tables = extract_tables_from_document(document)
                if tables:
                    self.display_extracted_tables(tables)
                else:
                    extracted_text = extract_text_from_document(document)
                    self.text_area.setText(extracted_text)
            else:
                QMessageBox.critical(self, "Error" if self.language == 'English' else "Hata", "Failed to process image." if self.language == 'English' else "Resim işleme başarısız oldu.")
        except Exception as e:
            logging.error(f"Failed to process image: {e}")
            QMessageBox.critical(self, "Error" if self.language == 'English' else "Hata", f"Failed to process image: {e}" if self.language == 'English' else f"Resim işleme başarısız oldu: {e}")

    def display_extracted_tables(self, tables):
        self.text_area.clear()
        for table in tables:
            for row in table:
                self.text_area.append("\t".join(row))
            self.text_area.append("\n")

    def save_to_excel(self, save_path):
        try:
            lines = self.text_area.toPlainText().splitlines()
            parsed_data = [line.split("\t") for line in lines]
            df = pd.DataFrame(parsed_data)
            df.to_excel(save_path, index=False, header=False)
            # Show confirmation message
            QMessageBox.information(self, "Success" if self.language == 'English' else "Başarılı",
                                    f"File saved as {save_path}" if self.language == 'English' else f"Dosya {save_path} olarak kaydedildi")
        except Exception as e:
            QMessageBox.critical(self, "Error" if self.language == 'English' else "Hata",
                                f"Failed to save as Excel: {e}" if self.language == 'English' else f"Excel olarak kaydedilemedi: {e}")

    def save_to_pdf(self, save_path):
        try:
            from reportlab.lib.pagesizes import letter
            from reportlab.pdfgen import canvas

            c = canvas.Canvas(save_path, pagesize=letter)
            text_object = c.beginText(40, 750)
            lines = self.text_area.toPlainText().splitlines()
            for line in lines:
                text_object.textLine(line)
            c.drawText(text_object)
            c.save()
            # Show confirmation message
            QMessageBox.information(self, "Success" if self.language == 'English' else "Başarılı",
                                    f"File saved as {save_path}" if self.language == 'English' else f"Dosya {save_path} olarak kaydedildi")
        except Exception as e:
            QMessageBox.critical(self, "Error" if self.language == 'English' else "Hata",
                                f"Failed to save as PDF: {e}" if self.language == 'English' else f"PDF olarak kaydedilemedi: {e}")

    def save_to_word(self, save_path):
        try:
            from docx import Document

            document = Document()
            lines = self.text_area.toPlainText().splitlines()
            for line in lines:
                document.add_paragraph(line)
            document.save(save_path)
            # Show confirmation message
            QMessageBox.information(self, "Success" if self.language == 'English' else "Başarılı",
                                    f"File saved as {save_path}" if self.language == 'English' else f"Dosya {save_path} olarak kaydedildi")
        except Exception as e:
            QMessageBox.critical(self, "Error" if self.language == 'English' else "Hata",
                                f"Failed to save as Word: {e}" if self.language == 'English' else f"Word olarak kaydedilemedi: {e}")

    def on_save_complete(self, success, message):
        if success:
            QMessageBox.information(self, "Success" if self.language == 'English' else "Başarılı", message)
        else:
            QMessageBox.critical(self, "Error" if self.language == 'English' else "Hata", message)

    def go_home(self):
        self.close()



class SaveThread(QThread):
    save_complete = pyqtSignal(bool, str)  # Signal to notify completion

    def __init__(self, ocr_app, file_format, save_path):
        super().__init__()
        self.ocr_app = ocr_app
        self.file_format = file_format
        self.save_path = save_path

    def run(self):
        try:
            if self.file_format == "Excel":
                self.ocr_app.save_to_excel(self.save_path)
            elif self.file_format == "Word":
                self.ocr_app.save_to_word(self.save_path)
            elif self.file_format == "PDF":
                self.ocr_app.save_to_pdf(self.save_path)
            self.save_complete.emit(True, f"File saved as {self.save_path}")
        except Exception as e:
            self.save_complete.emit(False, str(e))


class CroppingTool(QDialog):
    def __init__(self, image_path=None, cropped_image_save_path=None, language='English', parent=None, return_to_ocr=False):
        super().__init__(parent)
        self.setWindowTitle("Image Cropping Tool" if language == 'English' else "Resim Kırpma Aracı")
        self.setGeometry(100, 100, 1200, 800)
        self.image_path = image_path
        self.cropped_image_save_path = cropped_image_save_path
        self.language = language
        self.original_pixmap = None
        self.scale_factor = 1.0
        self.rect = None
        self.origin = None
        self.cropped_image_path = None
        self.return_to_ocr = return_to_ocr  # Flag to determine whether to return to OCR tool
        self.cropped = False  # Flag to track if a cropping action has been performed

        self.initUI()

    def initUI(self):
        layout = QVBoxLayout()

        # Add Name Input for the Cropped Image
        name_layout = QHBoxLayout()
        self.name_label = QLabel("Name:" if self.language == 'English' else "Adı:", self)
        self.name_input = QLineEdit(self)
        name_layout.addWidget(self.name_label)
        name_layout.addWidget(self.name_input)
        layout.addLayout(name_layout)

        self.scroll_area = QScrollArea(self)
        self.scroll_area.setWidgetResizable(True)
        layout.addWidget(self.scroll_area)

        self.canvas = QLabel(self)
        self.scroll_area.setWidget(self.canvas)

        button_layout = QHBoxLayout()
        self.zoom_in_button = QPushButton("+", self)
        self.zoom_in_button.clicked.connect(self.zoom_in)
        button_layout.addWidget(self.zoom_in_button)

        self.zoom_out_button = QPushButton("-", self)
        self.zoom_out_button.clicked.connect(self.zoom_out)
        button_layout.addWidget(self.zoom_out_button)

        self.upload_button = QPushButton("Upload New Image" if self.language == 'English' else "Yeni Resim Yükle", self)
        self.upload_button.clicked.connect(self.prompt_for_image)
        button_layout.addWidget(self.upload_button)

        self.home_button = QPushButton("Home" if self.language == 'English' else "Ana Sayfa", self)
        self.home_button.clicked.connect(self.close)
        button_layout.addWidget(self.home_button)

        layout.addLayout(button_layout)
        self.setLayout(layout)

        self.canvas.mousePressEvent = self.start_crop
        self.canvas.mouseMoveEvent = self.update_crop
        self.canvas.mouseReleaseEvent = self.end_crop  # This should map to the method defined below

        if self.image_path:
            self.load_image(self.image_path)

    def start_crop(self, event):
        self.origin = event.pos()
        self.rect = QRect(self.origin, self.origin)

    def update_crop(self, event):
        if self.origin:
            self.rect = QRect(self.origin, event.pos()).normalized()
            self.update_canvas()  # Redraw the image before drawing the new rectangle
            painter = QPainter(self.canvas.pixmap())
            painter.setPen(QPen(Qt.red, 2, Qt.SolidLine))
            painter.drawRect(self.rect)
            painter.end()
            self.canvas.repaint()

    def end_crop(self, event):  
        if self.rect:
            crop_rect = self.rect.normalized()
            cropped = self.original_pixmap.copy(int(crop_rect.left() / self.scale_factor), 
                                                int(crop_rect.top() / self.scale_factor), 
                                                int(crop_rect.width() / self.scale_factor), 
                                                int(crop_rect.height() / self.scale_factor))

            image_name = self.name_input.text().strip()
            if not image_name:
                image_name = "Cropped_Image"

            auto_save_path = os.path.join(self.cropped_image_save_path, f"{image_name}.png")
            cropped.save(auto_save_path)
            self.cropped_image_path = auto_save_path

            # Set the cropped flag to True since cropping was performed
            self.cropped = True

            # Show the pop-up message after cropping and saving the image
            QMessageBox.information(self, 
                                    'Image Saved' if self.language == 'English' else 'Resim Kaydedildi',
                                    f'The image was saved automatically in the database at:\n{auto_save_path}' if self.language == 'English' else f'Resim veritabanına otomatik olarak kaydedildi:\n{auto_save_path}')
            
            if self.return_to_ocr:
                self.accept()  # Close the cropping tool only if we're returning to OCR

    def update_canvas(self):
        scaled_pixmap = self.original_pixmap.scaled(int(self.original_pixmap.width() * self.scale_factor), 
                                                    int(self.original_pixmap.height() * self.scale_factor), 
                                                    Qt.KeepAspectRatio, Qt.SmoothTransformation)
        self.canvas.setPixmap(scaled_pixmap)

    def zoom_in(self):
        self.zoom(1.25)

    def zoom_out(self):
        self.zoom(0.8)

    def zoom(self, factor):
        self.scale_factor *= factor
        self.update_canvas()

    def get_cropped_image_path(self):
        return self.cropped_image_path

    def prompt_for_image(self):
        self.image_path, _ = QFileDialog.getOpenFileName(self, "Upload Image" if self.language == 'English' else "Resim Yükle", "", "Image files (*.jpg *.jpeg *.png *.bmp)")
        if self.image_path:
            self.load_image(self.image_path)

    def load_image(self, image_path):
        self.original_pixmap = QPixmap(image_path)
        if self.original_pixmap.isNull():
            QMessageBox.critical(self, "Error", "Failed to load image.")
            return

        self.scale_factor = min(self.width() / self.original_pixmap.width(),
                                self.height() / self.original_pixmap.height())
        self.update_canvas()


def process_document_with_document_ai(project_id, location, processor_id, image_path):
    """Process the image using Document AI to preserve layout."""
    client = documentai.DocumentProcessorServiceClient()
    name = f"projects/{project_id}/locations/{location}/processors/{processor_id}"
    mime_type = get_mime_type(image_path)
    with open(image_path, "rb") as image_file:
        image_content = image_file.read()
    raw_document = documentai.RawDocument(content=image_content, mime_type=mime_type)
    request = documentai.ProcessRequest(name=name, raw_document=raw_document)
    result = client.process_document(request=request)
    return result.document


def extract_text_from_document(document):
    """Extract the text from the processed Document AI output."""
    return document.text


def extract_tables_from_document(document):
    """Extracts tables from the processed Document AI output."""
    tables = []
    for page in document.pages:
        for table in page.tables:
            extracted_table = []
            for row in table.header_rows:
                row_data = []
                for cell in row.cells:
                    cell_text = get_text(cell.layout, document)
                    row_data.append(cell_text)
                extracted_table.append(row_data)
            for row in table.body_rows:
                row_data = []
                for cell in row.cells:
                    cell_text = get_text(cell.layout, document)
                    row_data.append(cell_text)
                extracted_table.append(row_data)
            tables.append(extracted_table)
    return tables


def get_text(layout, document):
    """Fetch the OCR text given a layout object."""
    response_text = ""
    for segment in layout.text_anchor.text_segments:
        start_index = int(segment.start_index)
        end_index = int(segment.end_index)
        response_text += document.text[start_index:end_index]
    return response_text


def get_mime_type(image_path):
    ext = os.path.splitext(image_path)[-1].lower()
    if ext in ['.jpg', '.jpeg']:
        return "image/jpeg"
    elif ext in ['.png']:
        return "image/png"
    else:
        raise ValueError(f"Unsupported image format: {ext}")


if __name__ == '__main__':
    app = QApplication(sys.argv)

    # Show the language selection window first
    language_window = LanguageSelectionWindow()
    language_window.exec_()

    if language_window.selected_language:
        main_window = MainApp(language_window.selected_language)
        main_window.show()
        sys.exit(app.exec_())