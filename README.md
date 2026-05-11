# GDS VDR Web App

## Features
- Select client: Hibiscus or TotalEnergies
- View existing ships
- Add new ship basic information
- Save vessel information in SQLite database
- Download editable Excel file using the original VDR template
- Protects only `GDS Meta` sheet with password: `GDS2022v2`

## Folder Structure
```text
vdr_web_app/
├── app.py
├── requirements.txt
├── vdr_data.db              # created automatically after first run
├── excel_templates/
│   ├── HML_VDR_v2402_A.xlsx
│   └── Total_VDR_v2402_A.xlsx
├── generated/               # generated Excel downloads
├── templates/
└── static/
```

## Run Steps

### 1. Open terminal in this folder
```bash
cd vdr_web_app
```

### 2. Create virtual environment
```bash
python -m venv venv
```

### 3. Activate virtual environment

Windows PowerShell:
```powershell
.\venv\Scripts\Activate.ps1
```

Ubuntu/Linux:
```bash
source venv/bin/activate
```

### 4. Install dependencies
```bash
pip install -r requirements.txt
```

### 5. Run app
```bash
python app.py
```

### 6. Open browser
```text
http://127.0.0.1:5000
```

## Important
- `GDS Meta` sheet is protected with password `GDS2022v2`.
- Other sheets remain editable.
- Excel export uses your provided sample files as templates.
