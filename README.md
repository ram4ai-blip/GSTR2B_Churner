# GSTR-2B Pivot Generator — Streamlit App

## What it does
1. You upload a GSTR-2B `.xlsx` file
2. Type a keyword to find the right sheet (e.g. `B2B`)
3. It reads the data from **Row 6 onwards** (skipping the title/header rows)
4. Builds a pivot grouped by **GSTIN of Supplier + Vendor Name** with:
   - Total **Invoice Value (₹)**
   - Total **Taxable Value (₹)**
5. Exports the pivot as a **new tab** inside your existing Google Sheet
   - If the tab name already exists, it auto-appends `(1)`, `(2)`, etc.

---

## Setup

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Google Service Account Setup
1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Create a project (or use existing)
3. Enable **Google Sheets API** and **Google Drive API**
4. Go to **IAM & Admin → Service Accounts → Create Service Account**
5. Download the **JSON key file**
6. Open your target Google Sheet → Share it with the service account email (give **Editor** access)

### 3. Run the app
```bash
streamlit run app.py
```

---

## How to use
| Field | What to enter |
|---|---|
| XLSX file | Your GSTR-2B Excel file |
| Sheet keyword | e.g. `B2B` — matches any sheet name containing this |
| Google Sheet URL | Full URL or just the Spreadsheet ID |
| Tab name | e.g. `Oct 25` — what to call the new tab |
| Service Account JSON | The key file downloaded from Google Cloud |

---

## Column mapping (fixed for GSTR-2B format)
| Column | Field |
|---|---|
| A | GSTIN of Supplier |
| B | Trade/Legal Name (Vendor Name) |
| F | Invoice Value (₹) |
| I | Taxable Value (₹) |

Header row is always expected at **Row 6**.

---
**Author** : Ramakrishna
