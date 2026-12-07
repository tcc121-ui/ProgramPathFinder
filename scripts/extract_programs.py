"""Build data/programs.json from the college catalog (.docx) plus the Program Map Planner workbook.

  * Program names, awards, codes, credits and the semester-by-semester required
    courses come from the catalog, so updating the catalog file updates the site.
  * Completion-path percentages (day, evening, online, campus, shortened) come from the
    Planner workbook's 'Program Metrics' and 'Program Index' tabs, joined on program code.

Usage:
  python scripts/extract_programs.py CATALOG.docx PLANNER.xlsx
"""
import sys, re, json, warnings
import docx
import pandas as pd
warnings.filterwarnings("ignore")

NB = " "
COURSE = re.compile(r"^([A-Z]{2,4}) (\d{3}[A-Z]?)\s*-\s*(.+)$")
SLOT = re.compile(r"^_+\s+_+\s*-\s*(.+)$")
ALT_CODE = re.compile(r"\b([A-Z]{2,4})\s(\d{3}[A-Z]?)\b")
PAREN_OR = re.compile(r"\(\s*or\s+([^)]*)\)", re.I)

def clean(t):
    return re.sub(r"\s+", " ", t.replace(NB, " ")).strip()

def parse_course_line(t):
    m = COURSE.match(t)
    if m:
        code, rest = f"{m.group(1)} {m.group(2)}", m.group(3)
        alts = []
        for g in PAREN_OR.findall(rest):
            alts += [f"{a} {b}" for a, b in ALT_CODE.findall(g)]
        higher = bool(re.search(r"\bor higher\b", rest, re.I))
        title = PAREN_OR.sub("", rest)
        title = re.sub(r"\bor higher\b", "", title, flags=re.I)
        title = re.sub(r"(\s+\d{1,2}(,\d{1,2})*)+\s*$", "", title)   # trailing footnote numbers
        title = re.sub(r"\s+\d{1,2}\s+(?=\()", " ", title)
        title = clean(title).rstrip(",")
        d = {"c": code, "t": title}
        if alts: d["alt"] = [a for a in dict.fromkeys(alts) if a != code]
        if higher: d["hi"] = 1
        return d
    m = SLOT.match(t)
    if m:
        label = re.sub(r"\d+$", "", clean(m.group(1))).strip()
        return {"e": label}
    return None

def course_credits(ps):
    out = {}
    for i, p in enumerate(ps):
        if p.style.name == "course":
            m = COURSE.match(clean(p.text))
            if not m: continue
            for q in ps[i + 1:i + 4]:
                mm = re.match(r"Credits:\s*([\d\-\.]+)", clean(q.text))
                if mm:
                    out[f"{m.group(1)} {m.group(2)}"] = mm.group(1); break
    return out

def parse_catalog(path):
    d = docx.Document(path)
    ps = d.paragraphs
    credits = course_credits(ps)
    progs, dept, typ, cur = [], None, None, None
    for p in ps:
        st, t = p.style.name, clean(p.text)
        if not t: continue
        if st in ("course", "Heading 2", "Heading 3", "page", "schoolcollege"):
            cur = None; continue                 # left the program section (e.g. course descriptions)
        if st == "department": dept = t
        elif st == "type": typ = t
        elif st == "program":
            cur = {"full": t, "name": t.rsplit(",", 1)[0].strip() if "," in t else t, "award": typ, "dept": dept,
                   "code": None, "min": None, "sem": [], "foot": []}
            progs.append(cur); sem = None; foot = False
        elif cur is None: continue
        elif re.match(r"^Program Code:?\s", t):
            cur["code"] = re.sub(r"^Program Code:?\s*", "", t).strip()
        elif st == "core_level1" and re.match(r"^Semester \d+", t):
            sem = {"n": t, "x": []}; cur["sem"].append(sem); foot = False
        elif st == "core_level2" and t.startswith("Semester Total"):
            if sem is not None: sem["cr"] = t.split(":", 1)[1].strip()
        elif st == "core_level1" and t.startswith("Program Total Minimum Credits"):
            cur["min"] = t.split(":", 1)[1].strip()
        elif st == "core_level1" and t.startswith("Program Footnotes"):
            foot = True
        elif foot and st in ("Normal", "adhoc"):
            cur["foot"].append(t)
        elif st in ("Normal", "adhoc") and sem is not None and not foot:
            c = parse_course_line(t)
            if c:
                if "c" in c: c["cr"] = credits.get(c["c"])
                sem["x"].append(c)
    return progs

def table(path, sheet):
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    h = raw.index[raw[0] == "Program"][0]
    d = raw.iloc[h + 1:].copy(); d.columns = raw.iloc[h]
    return d[d["Program"].notna()].reset_index(drop=True)

def num(v, nd=3):
    try: return round(float(v), nd)
    except Exception: return None

def norm(s):
    s = s.lower().replace("career studies certificate", "csc").replace("associate of applied science", "aas")
    return re.sub(r"[^a-z0-9]+", " ", s).strip()

def main(catalog, planner):
    progs = parse_catalog(catalog)
    metrics = table(planner, "Program Metrics")
    index = table(planner, "Program Index")
    idx = index.set_index("Program")
    code_of = {r["Program"]: str(r["Program Code"]).strip() for _, r in index.iterrows()}
    by_code, by_name = {}, {}
    for _, r in metrics.iterrows():
        p = r["Program"]; code = code_of.get(p)
        x = idx.loc[p] if p in idx.index else None
        if isinstance(x, pd.DataFrame): x = x.iloc[0]
        rec = dict(
            on=num(r["Online"]), dy=num(r["Day"]), ev=num(r["Evening"]), do=num(r["Day + Online"]),
            eo=num(r["Evening + Online"]), po=num(r["Portsmouth"]), no=num(r["Norfolk"]),
            ch=num(r["Chesapeake"]), vb=num(r["Virginia Beach"]), sh=num(r["Shortened terms (≤10 wk)"]),
            nc=int(r["Named required courses"]), div=r["Division / Pathway"], pa=p,
            sc=num(x["% Scheduled 26-27"]) if x is not None else None,
            fl=str(x["Flag"]) if x is not None else "",
            chn=int(x["Courses Not Consistent w/ 2025-26"]) if x is not None and pd.notna(x["Courses Not Consistent w/ 2025-26"]) else 0,
            bp=str(x["Best Completion Path 26-27"]) if x is not None else "")
        if code and code.lower() != "nan": by_code[code] = rec
        by_name[norm(p)] = rec
    out, unmatched = [], []
    for g in progs:
        rec = by_code.get(g["code"] or "") or by_name.get(norm(g["full"]))
        if rec is None:
            unmatched.append(g["full"])
        o = {"p": g["name"], "a": g["award"], "code": g["code"], "d": (rec or {}).get("div") or g["dept"],
             "c": g["min"], "sem": g["sem"], "foot": g["foot"]}
        if rec:
            o.update({k: v for k, v in rec.items() if k not in ("div", "pa")})
        out.append(o)
    json.dump(out, open("data/programs.json", "w"), separators=(",", ":"))
    m = re.search(r"(\d{4})\D{1,3}(\d{4})", catalog.replace("\\", "/").split("/")[-1])
    year = f"{m.group(1)}\u2013{m.group(2)[2:]}" if m else ""
    json.dump({"catalog_year": year, "programs": len(out)}, open("data/catalog.json", "w"))
    n_c = sum(1 for o in out for s in o["sem"] for x in s["x"] if "c" in x)
    print(f"{len(out)} catalog programs; {len(out)-len(unmatched)} matched to Planner metrics; {n_c} course lines")
    if unmatched:
        print("No Planner metrics for:", *unmatched, sep="\n  ")

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
