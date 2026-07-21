# BD B2B Scraper

LinkedIn-based executive contact scraper for Bangladesh B2B companies. Scrapes employee names, titles, and LinkedIn profiles by category, then exports a structured Excel dataset with seniority tier classification.

## Quick Start

### 1. Install dependencies

```bash
# Python (Playwright)
cd linkedin_verifier
python -m venv .venv
.venv\Scripts\activate
pip install playwright
playwright install msedge

# Node (ExcelJS)
cd ..
npm install
```

### 2. Run a category

```bash
python scrape_linkedin_phase.py "Finance & Banking"
```

An Edge browser window opens — log in to LinkedIn when prompted. The session is saved and reused for future runs.

### 3. Export to Excel

```bash
node export_executives.js
```

See [PROCESS.md](PROCESS.md) for the full methodology, all category commands, and output schema.

## Files

| File | Purpose |
|---|---|
| `scrape_linkedin_phase.py` | Main scraper — runs one industry category at a time |
| `export_executives.js` | Merges all category JSON files → Excel |
| `package.json` | Node dependencies (ExcelJS) |
| `PROCESS.md` | Full process documentation |

## Data files (not in repo)

| File | Why excluded |
|---|---|
| `executives_*.json` | Contains personal names and LinkedIn profiles |
| `companies_mega.json` | Proprietary company dataset |
| `linkedin_verifier/` | Contains live browser session / login cookies |
| `*.xlsx` | Output files with personal data |
