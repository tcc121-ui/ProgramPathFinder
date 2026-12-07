"""Build data/courses.json and data/meta.json from VXUSR122 class status exports.

Only the most recent 3 academic years are used (MAX_YEARS); older exports in raw/ are ignored.

Usage:  python scripts/build_data.py [raw_dir]      (default: raw/)

Drop any new VXUSR122 .xlsx exports into raw/ and run again. Files may overlap or be
repeated; sections are de-duplicated on Term + Class Nbr. Instructor names, section
numbers and class numbers are never written to the output.
"""
import sys, glob, json, re, datetime, warnings
import pandas as pd
warnings.filterwarnings("ignore")

RAW = sys.argv[1] if len(sys.argv) > 1 else "raw"
MAX_YEARS = 3   # keep only the most recent three academic years of class history
SHORT = {"7W1", "7W2", "5W1", "5W2", "8W1", "8W2", "9W", "10W", "10B", "6W1", "6W2", "4W1", "4W2", "3W", "2W"}
EVENING_START = datetime.time(17, 0)
SEASON_ORDER = {"Spring": 0, "Summer": 1, "Fall": 2}

def load(raw_dir):
    frames, files = [], []
    for f in sorted(glob.glob(f"{raw_dir}/*VXUSR122*.xlsx")):
        d = pd.read_excel(f, header=1)
        if "Term" not in d.columns:
            continue
        frames.append(d); files.append(f.split("/")[-1])
    if not frames:
        sys.exit("No VXUSR122 .xlsx files found in " + raw_dir)
    return pd.concat(frames, ignore_index=True), files

def term_parts(t):
    m = re.match(r"(\d{4}) (Spring|Summer|Fall)", str(t), re.I)
    return (int(m.group(1)), m.group(2).title()) if m else (None, None)

def acad_year(year, season):
    # Summer and Fall belong to the academic year that ends the following spring.
    return year if season in ("Summer", "Fall") else year - 1

def main():
    raw, files = load(RAW)
    n_rows = len(raw)
    raw = raw[raw["Term"].notna() & raw["Subject"].notna()].copy()
    parts = raw["Term"].map(term_parts)
    raw["year"] = [p[0] for p in parts]; raw["season"] = [p[1] for p in parts]
    raw = raw[raw["year"].notna()]
    raw["ay"] = [acad_year(y, s) for y, s in zip(raw["year"], raw["season"])]
    raw["course"] = raw["Subject"].str.strip() + " " + raw["Catalog"].astype(str).str.strip()
    raw = raw[raw["Class Stat"] != "Cancelled"]
    raw = raw[raw["ay"] > raw["ay"].max() - MAX_YEARS]    # drop anything older than the last 3 academic years

    # One row per section (Term + Class Nbr): extra rows are added rooms/instructors/meetings.
    raw["mtg"] = raw["Mtg Start"].notna() | raw["Days"].notna()
    raw = raw.sort_values(["Term", "Class Nbr", "mtg"], ascending=[True, True, False])
    sec = raw.groupby(["Term", "Class Nbr"], as_index=False).agg(
        course=("course", "first"), campus=("Campus", "first"), year=("year", "first"),
        season=("season", "first"), ay=("ay", "first"), session=("Session", "first"),
        facil=("Facil ID", "first"), mode=("Instructor Mode", "first"),
        start=("Mtg Start", "first"), seats=("Seats", "max"), filled=("Filled", "max"),
        comp=("Component", "first"), end=("End Date", "max"))
    # Lecture/lab pairs: keep the primary component so seats are not double counted.
    pri = sec.groupby(["Term", "course", "campus", "session"])["comp"].transform(lambda s: "LEC" if (s == "LEC").any() else s.iloc[0])
    sec = sec[sec["comp"] == pri]

    sec["online"] = sec["facil"].isin(["UVIRTUAL", "UVIRT_ZOOM"]) | (sec["mode"] == "Online")
    sec["in_person"] = ~sec["online"]
    sec["evening"] = sec["start"].map(lambda t: isinstance(t, datetime.time) and t >= EVENING_START)
    sec["short"] = sec["session"].isin(SHORT)
    sec["full"] = (sec["seats"] > 0) & (sec["filled"] >= sec["seats"])

    # Pattern window: last three COMPLETE academic years (Summer, Fall and Spring all loaded).
    seasons_by_ay = sec.groupby("ay")["season"].agg(lambda s: set(s))
    complete = sorted(a for a, ss in seasons_by_ay.items() if {"Summer", "Fall", "Spring"} <= ss)
    window = complete[-3:]
    # Seat-fill history only uses academic years that have fully ended (current-year enrollment is still in progress).
    sec["end"] = pd.to_datetime(sec["end"], errors="coerce")
    ay_end = sec.groupby("ay")["end"].max()
    today = pd.Timestamp(datetime.date.today())
    ended = [a for a in complete if pd.notna(ay_end.get(a)) and ay_end[a] < today]
    fill_window = ended[-2:]
    cur_ay = int(sec["ay"].max())
    cur = sec[sec["ay"] == cur_ay] if cur_ay not in complete else sec.iloc[0:0]

    out = {}
    for course, g in sec.groupby("course"):
        w = g[g["ay"].isin(window)]
        if w.empty:
            continue
        rec = {}
        for key, season in (("fa", "Fall"), ("sp", "Spring"), ("su", "Summer")):
            rec[key] = int(w[w["season"] == season]["ay"].nunique())
        rec["n"] = round(len(w) / max(1, w["ay"].nunique()), 1)  # avg sections per year
        rec["on"] = round(float(w["online"].mean()), 2)
        ip = w[w["in_person"]]
        rec["ev"] = round(float(ip["evening"].mean()), 2) if len(ip) else None
        rec["sh"] = round(float(w["short"].mean()), 2)
        camp = ip["campus"].value_counts()
        rec["cp"] = [c for c in ["Chesapeake", "Norfolk", "Portsmouth", "Virginia Beach"] if camp.get(c, 0) > 0]
        f = g[g["ay"].isin(fill_window) & (g["seats"] > 0)]
        if len(f) >= 3:
            rec["fl"] = round(float(f["filled"].sum() / f["seats"].sum()), 2)
            rec["fu"] = round(float(f["full"].mean()), 2)
        if len(cur):
            cg = cur[cur["course"] == course]
            rec["cu"] = {k: int(v) for k, v in cg.groupby("season").size().items()}  # sections so far this year
        last = g.sort_values(["year", "season"], key=lambda s: s.map(SEASON_ORDER) if s.name == "season" else s).iloc[-1]
        rec["la"] = f"{last['season']} {int(last['year'])}"
        out[course] = rec

    terms = sorted({(int(y), s) for y, s in zip(sec["year"], sec["season"])}, key=lambda t: (t[0], SEASON_ORDER[t[1]]))
    meta = {
        "built": datetime.date.today().isoformat(),
        "files": len(files), "rows_read": int(n_rows), "sections": int(len(sec)), "courses": len(out),
        "terms": [f"{s} {y}" for y, s in terms],
        "pattern_years": [f"{a}-{str(a + 1)[2:]}" for a in window],
        "current_year_terms_loaded": sorted(cur["season"].unique().tolist()) if len(cur) else [],
        "fill_years": [f"{a}-{str(a + 1)[2:]}" for a in fill_window],
        "latest_term": f"{terms[-1][1]} {terms[-1][0]}",
    }
    json.dump(out, open("data/courses.json", "w"), separators=(",", ":"), sort_keys=True)
    json.dump(meta, open("data/meta.json", "w"), indent=1)
    print(json.dumps(meta, indent=1))

if __name__ == "__main__":
    main()
