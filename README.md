# SCAPS IV Extractor

A web tool that parses **SCAPS-1D `.iv` output files** and exports all simulation results into a single, formatted Excel sheet — no installation required for end users.

![Python](https://img.shields.io/badge/Python-3.9%2B-blue) ![FastAPI](https://img.shields.io/badge/FastAPI-0.115-green) [![Vercel](https://img.shields.io/badge/Deployed-Vercel-black)](https://scaps-data-extract-9yx3.vercel.app/)

**Live:** [[https://scaps-data-extract-9yx3.vercel.app/](https://scaps-data-extract-9yx3.vercel.app/)

---](https://scaps-data-1b9a.vercel.app/)

## What it does

Upload one or more `.iv` files exported from SCAPS-1D. The tool extracts the key solar cell parameters from every simulation block and writes them into a clean Excel table:

| Parameter | Unit |
|-----------|------|
| Voc | V |
| Jsc | mA/cm² |
| FF | % |
| PCE (η) | % |
| Vmpp | V |
| Jmpp | mA/cm² |

Each row = one simulation. Multiple files and multiple simulation blocks per file are all combined into one sheet.

---

## Usage (web)

1. Open the deployed URL
2. Drag & drop your `.iv` files onto the upload zone (or click **browse**)
3. Click **Convert to Excel**
4. The `.xlsx` file downloads automatically

---

## Run locally

**Requirements:** Python 3.9+

```bash
# 1. Clone the repo
git clone https://github.com/Jaloliddin-Kulmatov/Scaps_data_extract.git
cd Scaps_data_extract

# 2. Install dependencies
pip install -r requirements.txt
pip install uvicorn

# 3. Start the API server
uvicorn api.process:app --reload --port 8000
```

Then open `index.html` directly in your browser (double-click the file). The page auto-detects localhost and routes to `http://localhost:8000`.

---

## CLI usage (no server needed)

```bash
python main.py                        # scan current directory for .iv files
python main.py path/to/folder         # scan a specific folder
python main.py file1.iv file2.iv      # specific files
```

The Excel file is saved in the same directory as the input files.

---

## Project structure

```
├── api/
│   └── process.py      # FastAPI serverless function (Vercel)
├── index.html          # Upload UI (static)
├── main.py             # Standalone CLI script
├── requirements.txt    # Python dependencies
└── vercel.json         # Vercel deployment config
```

---

## Deploy your own

[![Deploy with Vercel](https://vercel.com/button)](https://vercel.com/new)

1. Fork this repo
2. Import it in [Vercel](https://vercel.com/new)
3. Set **Framework Preset → Other**
4. Click **Deploy** — no build command or environment variables needed

---

## Supported file formats

| Extension | Notes |
|-----------|-------|
| `.iv` | Primary SCAPS-1D output format |
| `.dat` | Alternative SCAPS output |
| `.txt` | Plain-text SCAPS exports |
