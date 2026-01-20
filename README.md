# PDF to Excel Converter

This project extracts data from PDF files and converts them to Excel format.

## Setup Instructions

### 1. Create a Virtual Environment

```bash
python -m venv venv
```

### 2. Activate Virtual Environment

**On Windows (PowerShell):**
```bash
.\venv\Scripts\Activate.ps1
```

**On Windows (Command Prompt):**
```bash
venv\Scripts\activate.bat
```

**On macOS/Linux:**
```bash
source venv/bin/activate
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

### 4. Navigate to App Folder

```bash
cd app
```

### 5. Run the Script

```bash
python extract_to_excel.py
```

## Project Structure

- `app/` - Contains the main Python script
- `Excel/` - Output directory for generated Excel files
- `Voter Pdf/` - Input directory containing PDF files
- `requirements.txt` - Python dependencies

## Requirements

- Python 3.7+
- pdfplumber
- openpyxl
- pillow
