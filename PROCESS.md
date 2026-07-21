# BD B2B Scraper — Process Documentation

## Goal

Build a structured executive contact database for Bangladesh B2B companies across all major industries. The output is a categorized Excel file with real names, job titles, LinkedIn profile URLs, and company details — suitable for B2B outreach.

---

## Architecture Overview

```
companies_mega.json          ← master company list (7,635 BD companies)
        │
        ▼
scrape_linkedin_phase.py     ← per-category LinkedIn scraper
        │
        ├── DuckDuckGo search  →  finds correct LinkedIn company slug
        ├── LinkedIn /people/  →  scrapes employee cards
        └── Junior filter      →  removes entry-level roles
        │
        ▼
executives_<category>.json   ← per-category output (auto-resume safe)
        │
        ▼
export_executives.js         ← merges all categories → Excel
        │
        ▼
BD_B2B_Executives_<date>.xlsx
```

---

## Tech Stack

| Layer | Tool |
|---|---|
| Browser automation | Playwright (Python async) |
| Browser | Microsoft Edge (persistent profile) |
| Company search | DuckDuckGo `site:linkedin.com/company` |
| LinkedIn scraping | LinkedIn `/company/{slug}/people/` |
| Data storage | JSON (per-category, auto-saved after each company) |
| Excel output | ExcelJS (Node.js) |

---

## Phase-by-Phase Scraping Flow

### Step 1 — Find LinkedIn URL

For each company, the scraper first checks `confirmed_linkedin.json` (a manually curated cache of verified URLs). If not found or invalid:

```
DuckDuckGo search: "{company name} Bangladesh site:linkedin.com/company"
→ extract first valid slug (skip: search, jobs, pub)
→ verify the page actually loads on LinkedIn
→ if slug wrong, try DuckDuckGo again
```

This avoids slug-guessing (which failed on major companies like bKash, BRAC, Banglalink).

### Step 2 — Scrape Employee Cards

Navigate to `https://www.linkedin.com/company/{slug}/people/`

The page uses infinite scroll with a "Show more results" button. The scraper:
1. Clicks "Show more results" up to 8 times to paginate
2. Runs a JavaScript extraction on each card

### Step 3 — Card DOM Extraction

LinkedIn person cards have a specific structure. Each person appears as **two anchor tags** (photo link + name link). The title is **not inside the `<a>` tag** — it's in the parent `artdeco-entity-lockup__content` div.

```javascript
// Walk up to artdeco-entity-lockup__content
let content = nameAnchor;
for (let i = 0; i < 5; i++) {
    content = content.parentElement;
    if (content.className.includes('artdeco-entity-lockup__content')) break;
}
// Lines: [name, noise, title, ...]
const lines = content.innerText.split('\n').filter(s => !isNoise(s));
const title = lines[1];  // always index 1 after filtering
```

Noise patterns filtered out:
- `·\xa02nd` / `·\xa03rd` — connection badges (U+00B7 + U+00A0)
- `2nd degree connection`, `mutual connection`
- `Connect`, `Follow`, `Message`, `Pending`
- Ordinal-only strings: `2nd`, `3rd+`

### Step 4 — Junior Role Filtering

BD companies use non-standard role names, so a **blocklist** approach is used (remove obvious juniors, keep everything else) rather than a whitelist.

Blocked patterns:
```
intern / internship
management trainee / graduate trainee
trainee (standalone)
probationary officer
junior <anything>
teller / receptionist / data entry / front desk
fresher / fresh graduate / apprentice
student / undergraduate student
officer (standalone) / executive (standalone)
junior executive
customer service agent/representative/executive
support agent / voice|chat|email support agent
associate engineer/developer/analyst/officer/executive/consultant
```

### Step 5 — Auto-Save & Resume

After every company, results are written to `executives_<category>.json`. If the scraper is interrupted (Ctrl+C, crash, session timeout), re-running the same category command automatically skips already-processed companies.

```bash
python scrape_linkedin_phase.py "Finance & Banking"
# → resumes from last checkpoint
```

---

## Running the Scraper

### Prerequisites

```bash
# Python env (inside linkedin_verifier/)
pip install playwright
playwright install msedge

# Node deps
npm install
```

### First-time setup

1. Run any category — an Edge browser window will open
2. Log in to LinkedIn manually in that window
3. The session is saved in `linkedin_verifier/edge_profile/` and reused for all future runs

### Per-category commands

```bash
python scrape_linkedin_phase.py list                  # show all categories + counts
python scrape_linkedin_phase.py BPO
python scrape_linkedin_phase.py "Finance & Banking"
python scrape_linkedin_phase.py Manufacturing
python scrape_linkedin_phase.py "Pharma & Healthcare"
python scrape_linkedin_phase.py "IT Services"
python scrape_linkedin_phase.py Telecom
python scrape_linkedin_phase.py "E-Commerce"
python scrape_linkedin_phase.py "Media & Creative"
python scrape_linkedin_phase.py "Real Estate"
python scrape_linkedin_phase.py Logistics
python scrape_linkedin_phase.py Energy
python scrape_linkedin_phase.py Fintech
python scrape_linkedin_phase.py Consulting
python scrape_linkedin_phase.py "NGO/Development"
python scrape_linkedin_phase.py "Garments & Textile"
python scrape_linkedin_phase.py "Food & Agro"
python scrape_linkedin_phase.py "SME / General"
```

### Session expiry

If LinkedIn logs you out mid-run, the scraper now waits up to 3 minutes for you to re-login in the open Edge window instead of crashing.

### Kill Edge between categories

```powershell
Stop-Process -Name msedge -Force -ErrorAction SilentlyContinue
# wait ~10 seconds before running the next category
```

---

## Generating the Excel Output

```bash
node export_executives.js
# Output: BD_B2B_Executives_<date>.xlsx
```

### Excel sheet structure

| Sheet | Contents |
|---|---|
| ⭐ Top Executives | Tier 1 + 2 only (C-Suite, VP, Director, Head of) |
| 👥 HR Contacts | All HR / People / Talent roles |
| 📋 All Executives | Complete dataset |
| 📊 Summary | Stats dashboard + color legend |
| Per-category tabs | One tab per industry |

### Seniority tier system

| Tier | Color | Who |
|---|---|---|
| 1 | Gold | CEO, MD, Founder, Chairman, any C?O, Owner, Proprietor |
| 2 | Blue | VP, Director, Head of, General Manager, Country Manager |
| 3 | Green | Manager, Lead, AVP, Senior roles, Project Manager |
| 4 | White | Officer, Analyst, Consultant, Professional |

Rows are sorted: Tier 1 → 2 → 3 → 4 within each company, so decision-makers are always at the top.

### URL columns

All LinkedIn profile and company URLs are written as **plain text**. Google Sheets auto-converts them to clickable links on import. No `=HYPERLINK()` formula strings.

---

## Key Design Decisions

**Why DuckDuckGo instead of LinkedIn search?**
LinkedIn's own search requires Premium for company employee search. DuckDuckGo with `site:linkedin.com/company` finds the correct slug without any LinkedIn account restrictions.

**Why blocklist instead of whitelist for roles?**
BD companies use non-standard titles (e.g., "FAVP", "First Assistant Vice President", "Probationary Officer"). A whitelist of senior roles would miss many real decision-makers. Blocking only obvious junior patterns keeps coverage high.

**Why persistent Edge profile?**
LinkedIn detects headless browsers and Playwright fingerprints. Using a persistent Edge profile with a real human login session bypasses detection while keeping the session alive across multiple runs.

**Why save after every company?**
LinkedIn sessions expire, browsers crash, and scraping 7,000+ companies takes days. Saving after each company means any interruption loses at most one company's data.

---

## Output Data Schema

### `executives_<category>.json`
```json
[
  {
    "companyName": "bKash Limited",
    "category": "Finance & Banking",
    "website": "https://www.bkash.com",
    "companyLinkedIn": "https://www.linkedin.com/company/bkash",
    "linkedinStatus": "ok",
    "executives": [
      {
        "personName": "Kamal Quadir",
        "title": "CEO at bKash",
        "linkedinProfile": "https://www.linkedin.com/in/kamalquadir"
      }
    ]
  }
]
```

### Excel columns (All Executives sheet)
`T | Category | Company | Person Name | Title / Role | Department | Level | LinkedIn Profile | Company LinkedIn | Website`
