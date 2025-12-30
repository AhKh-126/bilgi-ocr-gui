# Bilgi OCR – Document Processing & Text Extraction Application

## Project Description
Bilgi OCR is a desktop-based Optical Character Recognition (OCR) application developed to demonstrate an end-to-end document processing pipeline. The application enables users to upload document images, manually crop regions of interest, and extract structured text data using a cloud-based OCR engine.

The project was developed as part of an academic senior design course for Istanbul Bilgi University archives and focuses on integrating graphical user interfaces, cloud APIs, and data processing workflows into a single, cohesive system.

---

## Key Features
- Desktop graphical user interface (GUI)
- Manual image cropping prior to OCR
- Cloud-based OCR using Google Document AI
- Export of extracted data to Excel, Word, or PDF format
- Configurable paths and processor settings
- Modular and reproducible project structure

---

## Technology Stack
- Python
- PyQt5 (GUI)
- Google Cloud Document AI
- pandas
- NumPy
- PyInstaller (for executable packaging)

---

## Repository Structure
bilgi_ocr_gui/
- Bilgi_OCR.py # Main application
- config.json # OCR processor configuration
- settings.json # Local output paths
- requirements.txt # Python dependencies
- README.md
- .gitignore
- icon.png
- icon.icns
- icon.ico
- credentials/ # Excluded from the repository
- env/ # Excluded virtual environment

---

## Configuration & Credentials
This application relies on Google Cloud Document AI for OCR functionality. Authentication is performed using a Google Cloud service account.

Credential files are intentionally excluded from this repository. Each user must configure their own Google Cloud project, enable the Document AI API, and provide valid authentication credentials locally.

This design ensures repository security, portability, and safe public sharing.

---

## Setup Instructions
- This project requires Python 3.11. Newer Python versions (e.g. 3.13 / 3.14) are currently not supported by some scientific libraries (NumPy, pandas) and may fail to install correctly.

### Environment Setup

1. Clone the git repository

2. Install Python 3.11:
- macOS (Homebrew):
```bash
    brew install python@3.11
```
- Linux:
```bash
    sudo apt install python3.11 python3.11-venv
```
- Windows: 
    Download Python 3.11 from:
    https://www.python.org/downloads/
        Make sure “Add Python to PATH” is checked during installation

3. Create and Activate Virtual Environment:
- macOS / Linux:
```bash
    python3.11 -m venv env
    source env/bin/activate
    pip install -r requirements.txt
    # run 'which python' to ensure that the correct python ('env/bin/python') is selected.
    # if python is aliased, run 'unalias python'
```

- Windows (PowerShell):
```powershell
    python3.11 -m venv env
    env\Scripts\activate
    pip install -r requirements.txt
```

### Google Cloud Configuration
To enable OCR functionality, users must:
- Create a Google Cloud project
- Enable the Document AI API
- Create a document processor
- Configure local authentication using a service account

### Running the GUI 
```bash
python Bilgi_OCR.py 
# Same for windows (PowerShell)
``` 

After launching, the GUI allows users to:
1. Upload a document image
2. Select and crop regions of interest
3. Submit cropped images for OCR processing
4. Review extracted text and modify it if needed
5. Export results to the desired file format

### Optional: Executable Build using pyinstaller
PyInstaller is used only for packaging, not for running the application during development.

- macOS / Linux:
1. Generate the .spec file (with icon)
```bash
    pyinstaller --windowed --icon icon.icns Bilgi_OCR.py
```   
2. Build the executable
```bash
    pyinstaller --noconfirm Bilgi_OCR.spec
```  

- Windows (PowerShell):
1. Generate the .spec file (with icon)
```powershell
    pyinstaller --windowed --icon icon.ico Bilgi_OCR.py
```   
2. Build the executable
```powershell
    pyinstaller --noconfirm Bilgi_OCR.spec
```  
The executable can be found in 'dist/' folder without the need to use python to run the code

---

## Known Limitations
- OCR functionality requires an active Google Cloud account
- Usage limits may apply depending on the selected cloud billing tier
- Current implementation is optimized for printed English and Turkish text
- File paths in configuration files are system-dependent

---

## Future Work
- Offline OCR support
- Multi-language processing
- Batch document handling
- Database integration
- Cross-platform installer
- Enhanced logging and error handling

---

## Academic Context
Developed by Ahmed Khaled under the supervision of Dr. İbrahim Başar Aka
MECA 492 – Senior Design Project II
Istanbul Bilgi University