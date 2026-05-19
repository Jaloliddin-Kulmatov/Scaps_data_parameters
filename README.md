# SCAPS IV Extractor

A web tool that parses **SCAPS-1D `.iv` output files** and exports all simulation results into a single Excel sheet — runs entirely in the browser, no installation or server required.

![JavaScript](https://img.shields.io/badge/Client--side-JavaScript-yellow) ![Static](https://img.shields.io/badge/No%20server-Static%20only-brightgreen) [![Vercel](https://img.shields.io/badge/Deployed-Vercel-black)](https://scaps-data-extract-9yx3.vercel.app/)

**Live:** [https://scaps-data-extract-9yx3.vercel.app/](https://scaps-data-extract-9yx3.vercel.app/)

---

## What it does

Upload one or more `.iv` files exported from SCAPS-1D. The tool extracts solar cell parameters from every simulation block and writes them into a clean Excel table.

**Fixed output columns (solar cell results):**

| Parameter | Unit |
|-----------|------|
| Voc | V |
| Jsc | mA/cm² |
| FF | % |
| PCE (η) | % |
| Vmpp | V |
| Jmpp | mA/cm² |

**Auto-discovered columns:** Any additional parameters found in the file (e.g. layer thickness, temperature, surface recombination velocities) are automatically detected and added as columns — no configuration needed. If a file has 4 extra parameters, 4 columns are added; if it has 10, all 10 appear.

Each row = one simulation. All files and all simulation blocks are combined into one sheet.

---

## Usage (web)

1. Open **[scaps-data-extract-9yx3.vercel.app](https://scaps-data-extract-9yx3.vercel.app/)**
2. Drag & drop one or more `.iv` files, or click **browse** (hold `Cmd`/`Ctrl` to select multiple)
3. Click **Convert to Excel**
4. The `.xlsx` file downloads automatically

> **No file size limit** — processing happens in your browser, files are never uploaded or stored.

---

## Run locally

No server needed. Just open the file:

1. Clone the repo:
```bash
git clone https://github.com/Jaloliddin-Kulmatov/Scaps_data_extract.git
```
2. Double-click `index.html` to open it in any browser
3. Upload files and convert

That's it.

---

## CLI usage (Python)

For batch processing from the command line:

```bash
# Install dependencies (first time only)
pip install -r requirements.txt

python main.py                        # scan current directory for .iv files
python main.py path/to/folder         # scan a specific folder
python main.py file1.iv file2.iv      # specific files
```

The Excel file is saved in the same directory as the input files.

---

## Project structure

```
├── api/
│   └── process.py      # FastAPI serverless function (for CLI/API use)
├── index.html          # Web UI — fully client-side, no server needed
├── main.py             # Standalone CLI script
├── requirements.txt    # Python dependencies (CLI only)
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
