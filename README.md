# Program Path Finder

Student-facing page that shows which programs can be completed by day, evening, online, campus or shortened terms, with a course-by-course plan built from the catalog and class section history.

## Files
- `index.html` — the site (static; works on GitHub Pages)
- `data/programs.json` — programs, required courses by semester, and path percentages
- `data/courses.json` — per-course history (terms, online/evening share, campuses, how often sections fill)
- `data/meta.json`, `data/catalog.json` — build dates, terms covered, catalog year
- `scripts/extract_programs.py` — reads the catalog (.docx) and the Program Map Planner (.xlsx)
- `scripts/build_data.py` — reads VXUSR122 class status exports from `raw/`

## Update each year (or each term)
1. Put new VXUSR122 `.xlsx` exports in `raw/` (overlapping or repeated files are fine; sections are de-duplicated). Only the most recent 3 academic years are used; older exports are ignored.
2. `python scripts/build_data.py`
3. When the catalog or Planner changes: `python scripts/extract_programs.py CATALOG.docx PLANNER.xlsx`
4. Commit the `data/` folder. Do not commit `raw/` or the Excel/Word source files.

Requires Python 3 with `pandas`, `openpyxl`, `python-docx`.

## Privacy
`raw/` holds instructor names and enrollment detail. It is git-ignored and must stay out of the repo. The build writes only course-level summaries: no instructor names, section numbers or class numbers.

## Branding
Colors and type follow tcc.edu: navy #003a5c, deep navy #01283f, sky #99d9eb, bright blue #00a1cc; Barlow Condensed (italic, uppercase) for headings and Barlow for body text.
To show the official logo, add the file as `assets/tcc-logo.png` (about 52 px tall works well). Until then the header shows the TCC name as text.
