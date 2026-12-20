# University of Mannheim — Live Exchange Course Planner

**Live Interactive App:** [https://atacankck.github.io/mannheim-course-planner/](https://atacankck.github.io/mannheim-course-planner/)

A pure-Python catalog scraper and interactive browser timetable scheduler for exchange students at the **University of Mannheim**, pulling live English-taught course offerings directly from [`uni-mannheim.de`](https://www.uni-mannheim.de/en/academics/coming-to-mannheim/exchange-students/courses/course-catalog/).

> **Latest live catalog snapshot:** **333 unique English-taught courses** across 10 schools (`306` scheduled, `27` TBA), dynamically loaded by `docs/index.html` from `docs/data/courses.json` — plus an automated weekly GitHub Action (`.github/workflows/update-catalog.yml`) to keep GitHub Pages current.

---

## Features

- **Live Catalog Ingestion (`scripts/fetch_catalog.py`):** Scrapes all 10 University of Mannheim exchange catalog pages politely with `requests` + stdlib `html.parser` (zero external browser/Node dependencies), deduplicates cross-listed courses across schools, and exports both `docs/data/courses.json` and a formatted 2-sheet Excel workbook (`outputs/mannheim_english_courses.xlsx`).
- **Complete Schedule Expansion:** Accurately normalizes weekly, fortnightly, single-date, block (Mon–Fri), block+Saturday, and warning-flagged (`⚠`) catalog rows into exact ISO session dates.
- **Exact Date-Level Conflict Detection (`docs/index.html`):** Pairwise date-and-time overlap checking catches single-date workshop clashes against recurring weekly lectures, flags TBA/incomplete schedules explicitly, and offers a **"Compatible only"** filter plus a one-click **"Load edge-case demo"** button.
- **Zero-Backend GitHub Pages Deployment:** Open `docs/index.html` on GitHub Pages (or via `python -m http.server -d docs`), upload custom freshly scraped `courses.json` files directly in the browser, persist selections in `localStorage`, and export selected timetables to CSV.

---

## Quick Start

```bash
pip install -r requirements.txt

# 1. Fetch fresh live courses directly from uni-mannheim.de
python scripts/fetch_catalog.py

# 2. Preview the interactive planner locally
python -m http.server 8000 -d docs
# Open http://localhost:8000

# 3. Run unit tests (HTML parsing, recurrence expansion, 1-date clash & TBA checks)
pytest -v
```

*(Pass `--include-german` to `fetch_catalog.py` if you also want German-taught courses included.)*

---

## Repository Structure

```text
mannheim-course-planner/
├── scripts/
│   └── fetch_catalog.py            # Live uni-mannheim.de scraper -> JSON + Excel
├── docs/                           # Ready for GitHub Pages (Source: /docs)
│   ├── index.html                  # Interactive 16-week timetable & conflict solver
│   └── data/courses.json           # Live-fetched catalog consumed by index.html
├── outputs/
│   └── mannheim_english_courses.xlsx
├── tests/
│   └── test_catalog_and_conflicts.py
└── .github/workflows/
    └── update-catalog.yml          # Optional weekly refresh workflow
```

---

## Disclaimer & Usage Note
Built for personal exchange-semester academic planning. Course schedules, rooms, exams, and holiday cancellations are subject to change—always verify final enrollments on University of Mannheim **Portal2**.
