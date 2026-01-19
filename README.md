# DocGen (CSV/XLSX → DOCX Generator)

DocGen is a simple Streamlit web app that generates clean, fully editable **Word (.docx)** documents from a **CSV/XLSX** data file and a **Word template**.

The main goal is to eliminate manual copy/paste from Excel → Word and keep formatting consistent by using a template-driven approach.

---

## ✅ Features

- Upload a **CSV or XLSX** file
- Upload a **Word template (.docx)** with placeholders like `{{name}}`
- Automatically maps placeholders to matching CSV column names (when possible)
- Manual field mapping when placeholder names differ
- Generate:
  - **ONE document** for a selected record
  - **ZIP archive** with documents for all rows
- Removes clickable hyperlinks from the output (plain text only)
- Output stays fully editable in Microsoft Word

---

## 📄 How it works

1. Upload a CSV/XLSX file (your data source)
2. Upload a DOCX template with placeholders, for example:

Hello {{name}}

Email: {{email}}
Address: {{address}}

3. Select a record
4. Click **Generate ONE** or **Generate ALL (ZIP)**

---

## 🧪 Sample files

If you don’t have test files, the app provides:
- a **sample CSV**
- a **template instructions file** you can copy into Word to create a template quickly

---

## ⚙️ Requirements

- Python 3.10+ recommended
- Dependencies are listed in `requirements.txt`

---

## 🚀 Run locally

```bash
# 1) Create and activate venv
python3 -m venv .venv
source .venv/bin/activate

# 2) Install dependencies
pip install -r requirements.txt

# 3) Run Streamlit app
streamlit run app/main.py

The app will start here:
	•	http://localhost:8501

⸻