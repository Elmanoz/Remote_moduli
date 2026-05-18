# OCR to Excel Generator

This is a Streamlit application that extracts data and purchased product information from PDF and image modules using OCR and outputs it to an Excel file.

## Prerequisites

You need the following system packages installed to run Tesseract OCR and process PDFs:

### Ubuntu/Debian
```bash
sudo apt-get update
sudo apt-get install -y tesseract-ocr tesseract-ocr-ita poppler-utils
```

### macOS (using Homebrew)
```bash
brew install tesseract tesseract-lang poppler
```

## Setup

1. Create a virtual environment and install the Python dependencies:
```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

2. Run the application:
```bash
streamlit run app.py
```

## Features

- Upload multiple PDF, PNG, JPG, or JPEG files.
- Extracts standard fields: Ragione Sociale, Partita IVA, Codice Fiscale, Indirizzo, Prov., Città, CAP, Codice Univoco Fatt (SDI), PEC.
- Identifies purchased products and quantities.
- Generates a downloadable `.xlsx` file with the extracted data.
