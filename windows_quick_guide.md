# 📄 NCEL PO Generator - Windows Setup Guide

Quick setup guide for Windows systems.

---

## 📥 Step 1: Install Python

1. Download Python 3.8+ from https://www.python.org/downloads/
2. **Important**: Check "Add Python to PATH" during installation
3. Verify installation:

```powershell
python --version
pip --version
```

---

## 📥 Step 2: Install LibreOffice

1. Download from https://www.libreoffice.org/download/download/
2. Run installer (default settings are fine)
3. Default path: `C:\Program Files\LibreOffice`

---

## 📥 Step 3: Install unoconv

```powershell
pip install unoconv
```

Verify:

```powershell
unoconv --version
```

---

## 📦 Step 4: Setup Project

### Create Project Folder

```powershell
# Create and navigate to project folder
mkdir ncel-po-generator
cd ncel-po-generator

# Create required folders
mkdir scripts
mkdir temp_outputs
```

### Create Virtual Environment

```powershell
# Create virtual environment
python -m venv venv

# Activate it
.\venv\Scripts\activate
```

You should see `(venv)` in your terminal.

### Install Dependencies

Create `requirements.txt`:

```txt
flask==3.0.0
python-docx==1.1.0
docxtpl==0.16.7
Jinja2==3.1.2
unoconv==0.9.0
setuptools==80.9.0
```

Install:

```powershell
pip install -r requirements.txt
```

---

## 📝 Step 5: Create Project Files

### File Structure

```
ncel-po-generator/
├── venv/
├── scripts/
│   └── pdfGenerationByDocx.py
├── temp_outputs/
├── application.py
├── requirements.txt
└── PO_Template.docx
```

### 1. Create `scripts/pdfGenerationByDocx.py`

Copy the code from the "Updated PDF Generator with docxtpl" artifact.

### 2. Create `application.py`

Copy the code from the "Updated Flask Application" artifact.

### 3. Create `PO_Template.docx`

1. Open MS Word
2. Copy content from "Ready-to-Use PO Template" artifact
3. Save as `PO_Template.docx` in project root

---

## 🚀 Step 6: Start Server

```powershell
# Make sure virtual environment is activated
.\venv\Scripts\activate

# Start server
python application.py
```

You should see:

```
============================================================
NCEL PDF Generation Service Starting...
Template file: PO_Template.docx
Temp directory: temp_outputs
============================================================
 * Running on http://0.0.0.0:5000
```

---

## 🧪 Step 7: Test API

### Test with PowerShell

Save this as `test.json`:

```json
{
  "po_details": {
    "po_number": "TEST001",
    "po_date": "30/09/2025",
    "shipment_period": "October 2025",
    "delivery_location": "Mumbai"
  },
  "vendor": {
    "vendor_name": "Test Vendor",
    "vendor_phone": "1234567890",
    "vendor_email": "test@vendor.com",
    "vendor_gstin": "TEST123456"
  },
  "bill_to": {},
  "ship_to": {},
  "metadata": {
    "created_date": "30-09-2025",
    "created_by": "Admin",
    "modified_by": "",
    "modified_date": ""
  },
  "items": [
    {
      "item_code": "T001",
      "item_description": "Test Rice",
      "hsn_code": "1234",
      "qty_mt": "10",
      "rate_per_mt": "1000",
      "amount": "10000",
      "gst_percent": "5",
      "gst_amount": "500",
      "gross_amount": "10500"
    }
  ]
}
```

Test:

```powershell
curl -X POST http://localhost:5000/files/pdf/generate `
  -H "Content-Type: application/json" `
  -d "@test.json"
```

### Test with Python

Create `test_api.py`:

```python
import requests
import json
import base64

payload = {
    "po_details": {
        "po_number": "TEST001",
        "po_date": "30/09/2025",
        "shipment_period": "October 2025",
        "delivery_location": "Mumbai"
    },
    "vendor": {
        "vendor_name": "Test Vendor",
        "vendor_phone": "1234567890",
        "vendor_email": "test@vendor.com",
        "vendor_gstin": "TEST123456"
    },
    "bill_to": {},
    "ship_to": {},
    "metadata": {
        "created_date": "30-09-2025",
        "created_by": "Admin",
        "modified_by": "",
        "modified_date": ""
    },
    "items": [
        {
            "item_code": "T001",
            "item_description": "Test Rice",
            "hsn_code": "1234",
            "qty_mt": "10",
            "rate_per_mt": "1000",
            "amount": "10000",
            "gst_percent": "5",
            "gst_amount": "500",
            "gross_amount": "10500"
        }
    ]
}

url = "http://localhost:5000/files/pdf/generate"
response = requests.post(url, json=payload)

print(f"Status: {response.status_code}")

if response.status_code == 200:
    result = response.json()
    pdf_data = base64.b64decode(result['data']['pdf'])
    with open('output.pdf', 'wb') as f:
        f.write(pdf_data)
    print("✅ PDF saved as output.pdf")
else:
    print(f"❌ Error: {response.json()}")
```

Run:

```powershell
python test_api.py
```

---

## 🔧 Common Issues

### Issue: unoconv not found

**Fix:**

```powershell
# Find Python Scripts folder
where python
# Example: C:\Users\YourName\AppData\Local\Programs\Python\Python311

# Add to PATH or use full path in pdfGenerationByDocx.py:
# Line 237: Change to full path
result = subprocess.run(
    [r'C:\Users\YourName\AppData\Local\Programs\Python\Python311\Scripts\unoconv.exe',
     '-f', 'pdf', modified_docx_path],
    ...
)
```

### Issue: Virtual environment activation fails

**Fix:**

```powershell
# Allow script execution
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser

# Then activate
.\venv\Scripts\activate
```

### Issue: Port 5000 already in use

**Fix:**

```powershell
# Find and kill process
netstat -ano | findstr :5000
taskkill /PID <PID> /F

# Or change port in application.py (last line)
app.run(debug=True, host='0.0.0.0', port=5001)
```

### Issue: LibreOffice not found

**Fix:**
Add LibreOffice to PATH:

1. Open System Properties → Environment Variables
2. Edit `Path` variable
3. Add: `C:\Program Files\LibreOffice\program`
4. Restart terminal

---

## 📋 Quick Checklist

- [ ] Python 3.8+ installed
- [ ] LibreOffice installed
- [ ] unoconv installed (`pip install unoconv`)
- [ ] Virtual environment created (`python -m venv venv`)
- [ ] Virtual environment activated (`.\venv\Scripts\activate`)
- [ ] Dependencies installed (`pip install -r requirements.txt`)
- [ ] All files created (application.py, pdfGenerationByDocx.py, PO_Template.docx)
- [ ] Server started (`python application.py`)
- [ ] Test successful

---

## 🎯 Daily Usage

```powershell
# 1. Navigate to project
cd ncel-po-generator

# 2. Activate environment
.\venv\Scripts\activate

# 3. Start server
python application.py

# Server runs on http://localhost:5000
```

---

## 📞 API Endpoints

**Health Check:**

```
GET http://localhost:5000/health
```

**Generate PDF:**

```
POST http://localhost:5000/files/pdf/generate
Content-Type: application/json

{
  "po_details": {...},
  "vendor": {...},
  "metadata": {...},
  "items": [...]
}
```

**Response:**

```json
{
  "status": "success",
  "data": {
    "pdf": "base64_encoded_pdf",
    "size_bytes": 123456,
    "po_number": "TEST001"
  }
}
```

---

That's it! You're ready to generate PDFs. 🚀
