#!/usr/bin/env python3
"""
FASTENER BOM COMBINER
---------------------
Combines any number of machine-wise fastener BOM (application list) Excel files
into ONE order list, with a final quantity comparison (combined vs source files).

HOW TO USE
  1. Install once:      pip install openpyxl
  2. Put this script in the folder that has the BOM .xlsx files and run:
         python fastener_combine.py
     (or double-click it on Windows)
  Other ways:
         python fastener_combine.py FILE1.xlsx FILE2.xlsx ...  -o OUT.xlsx
         python fastener_combine.py C:\\path\\to\\folder --spare 0.05
         python fastener_combine.py --keep-all        (do not drop older versions)
         python fastener_combine.py --moc             (nuts/washers split by bolt material)
         python fastener_combine.py --qty FILE.xlsx=3  (that file is for 3 machines; each sheet = ONE machine)

WHAT IT DOES
  * Finds the columns by their heading names (BOLT QTY, NUT QTY, PLAIN WASHER,
    SPRING WASHER ...), so column order may differ between files.
  * If two files are for the same JOB + MACHINE, only the one with the later
    "DT. OF PRINT" is counted (use --keep-all to count both).
  * Bolts are grouped by type + size + length + grade (SS 304 and 10.9 stay separate); nuts and washers by size.
  * Output keeps formulas live: each source file is copied to an SRC_ tab and the
    totals are SUMIFS formulas reading from those tabs.
  * Adds a spare-allowance cell (Order Qty = Total Qty + spare, rounded up) and a
    final quantity comparison block.
"""
import argparse
import datetime as dt
import glob
import os
import re
import sys

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

OUT_DEFAULT = "COMBINED_FASTENER_ORDER_LIST.xlsx"
FONT = "Calibri"

# ----------------------------------------------------------------- reading ---
def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def clean(v):
    return str(v).strip() if v is not None else ""


def find_layout(ws):
    """Return (header_row, {field: column_index}) or None if sheet is not a BOM list."""
    for r in range(1, 25):
        vals = [clean(c.value).upper() for c in ws[r]]
        if not any(v.startswith("BOLT QTY") for v in vals):
            continue
        m, notes = {}, []
        for i, u in enumerate(vals, 1):
            if not u:
                continue
            if "TYPE" in u and "BOLT" in u:
                m["type"] = i
            elif u == "BOLT":
                m["size"] = i
            elif u.startswith("LENGTH"):
                m["length"] = i
            elif "TENSILE" in u or "MAKE" in u:
                m["grade"] = i
            elif "BOLT" in u and "QTY" in u:
                m["bolt"] = i
            elif "NUT" in u and "QTY" in u:
                m["nut"] = i
            elif "SPRING" in u:
                m["spring"] = i
            elif "PLAIN" in u:
                m["plain"] = i
            elif "WASHER" in u:            # one generic washer column
                m["plain"] = i
                notes.append('single "%s" column treated as PLAIN washers' % u.title())
            elif "APPLICATION" in u:
                m["app"] = i
        if all(k in m for k in ("size", "length", "bolt")):
            return r, m, notes
    return None


def parse_date(text):
    mt = re.search(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})", text or "")
    if not mt:
        return None
    d, mo, y = int(mt.group(1)), int(mt.group(2)), int(mt.group(3))
    y += 2000 if y < 100 else 0
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


def read_meta(ws, header_row):
    machine, printed, job, hdr = "", None, "", {}
    for r in range(1, header_row):
        for c in ws[r]:
            t = clean(c.value)
            u = t.upper()
            if u.startswith("MACHINE") and not machine:
                machine = t.split(":", 1)[-1].strip(" -:")
            if u.startswith("JOB NO") and not job:
                job = t.split(":", 1)[-1].strip(" -:")
            for key, label in (("rev", "REVISION NO"), ("prepared", "PREPARED BY"), ("checked", "CHECKED BY"), ("approved", "APPROVED BY")):
                if u.startswith(label) and key not in hdr:
                    hdr[key] = t.split(":", 1)[-1].strip(" -:")
            if r == 1 and t and "company" not in hdr:
                hdr["company"] = t
            if "DT. OF PRINT" in u or "DT OF PRINT" in u:
                printed = parse_date(t) or printed
    return machine, printed, job, hdr


def read_file(path):
    wb = openpyxl.load_workbook(path)
    for ws in wb.worksheets:
        lay = find_layout(ws)
        if not lay:
            continue
        hr, m, notes = lay
        machine, printed, job, hdr = read_meta(ws, hr)
        rows = []
        for r in range(hr + 1, ws.max_row + 1):
            first = clean(ws.cell(r, 1).value).upper()
            if first.startswith("TOTAL"):
                break
            size = clean(ws.cell(r, m["size"]).value)
            if not size:
                continue                    # section heading rows
            g = lambda k: ws.cell(r, m[k]).value if k in m else None
            rows.append(dict(
                type=clean(g("type")) or "BOLT",
                size=size,
                length=g("length"),
                grade=clean(g("grade")) or "NOT STATED",
                bolt=num(g("bolt")), nut=num(g("nut")),
                plain=num(g("plain")), spring=num(g("spring")),
                app=clean(g("app")),
                src_row=r,
            ))
        others = [w.title for w in wb.worksheets if w is not ws]
        return dict(path=path, name=os.path.basename(path), sheet=ws.title, machine=machine, job=job, hdr=hdr,
                    printed=printed, rows=rows, notes=notes, other_sheets=others)
    return None


# ------------------------------------------------------------------ helpers ---
def size_key(sz):
    s = sz.upper()
    mt = re.match(r"M(\d+(\.\d+)?)", s)
    if mt:
        return (0, float(mt.group(1)), s)
    mt = re.match(r"(\d+)(?:\s+(\d+)/(\d+)|/(\d+))?", s)
    if mt:
        whole = int(mt.group(1))
        if mt.group(2):
            whole += int(mt.group(2)) / int(mt.group(3))
        elif mt.group(4):
            whole = whole / int(mt.group(4))
        return (1, whole, s)
    return (2, 0, s)


def tab_name(stem, used):
    s = re.sub(r"(?i)^p[_ ]?\d+[_ ]", "", stem)
    s = re.sub(r"(?i)[_ ]?fastener[_ ]?bom", "", s)
    s = re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_").upper() or "FILE"
    base, n = ("SRC_" + s)[:28], 1
    name = base
    while name in used:
        n += 1
        name = f"{base[:26]}_{n}"
    used.add(name)
    return name


# -------------------------------------------------------------------- build ---
def build(sources, out_path, spare, moc=False):
    thin = Side(style="thin")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold, norm = Font(name=FONT, bold=True), Font(name=FONT)
    blue, ital = Font(name=FONT, color="0000FF"), Font(name=FONT, italic=True)
    grey, lgrey = PatternFill("solid", fgColor="D9D9D9"), PatternFill("solid", fgColor="F2F2F2")
    yel, org = PatternFill("solid", fgColor="FFFF00"), PatternFill("solid", fgColor="FCE4D6")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "COMBINED ORDER LIST"

    # same grade written differently (e.g. "SS 304" / "SS304") -> one spelling, so grouping and formulas agree
    canon = {}
    for s in sources:
        for r in s["rows"]:
            r["grade"] = canon.setdefault(re.sub(r"\s+", "", r["grade"]).upper(), re.sub(r"\s+", " ", r["grade"]))

    # source tabs: normalised copies (A type, B size, C length, D bolt, E nut, F plain, G spring, H application, I source row)
    used, tabs = set(), []
    for s in sources:
        t = wb.create_sheet(tab_name(os.path.splitext(s["name"])[0], used))
        hdr = ["TYPE", "SIZE", "LENGTH", "BOLT QTY", "NUT QTY", "PLAIN WASHER QTY",
               "SPRING WASHER QTY", "APPLICATION", "ROW IN " + s["name"], "GRADE"]
        for j, h in enumerate(hdr, 1):
            c = t.cell(1, j, h); c.font = bold; c.fill = grey
        for i, r in enumerate(s["rows"], 2):
            vals = [r["type"], r["size"], r["length"], r["bolt"], r["nut"], r["plain"], r["spring"], r["app"], r["src_row"], r["grade"]]
            for j, v in enumerate(vals, 1):
                t.cell(i, j, v).font = norm
        for col, w in zip("ABCDEFGHIJ", [12, 8, 9, 10, 10, 18, 18, 45, 22, 18]):
            t.column_dimensions[col].width = w
        t.freeze_panes = "A2"
        t["K1"] = "NO. OF MACHINES"; t["K1"].font = bold
        t["L1"] = s.get("machines", 1); t["L1"].font = Font(name=FONT, bold=True, color="0000FF"); t["L1"].fill = yel
        t.column_dimensions["K"].width = 18
        s["tab"], s["last"] = t.title, max(2, len(s["rows"]) + 1)
        tabs.append(s)

    rng = lambda s, col: f"{s['tab']}!${col}$2:${col}${s['last']}"
    allrows = [r for s in sources for r in s["rows"]]

    def uniq_bolts():
        keys = {(r["type"].upper(), r["size"], r["length"], r["grade"]) for r in allrows}
        return sorted(keys, key=lambda k: (k[0] != "HEX BOLT", k[0], size_key(k[1]), num(k[2]), k[3]))

    def uniq_items(f):
        """(size, grade) pairs. With moc=True nuts/washers are split by the material of their bolt."""
        keys = {(r["size"], r["grade"] if moc else None) for r in allrows if r[f] > 0}
        return sorted(keys, key=lambda k: ((k[1] or ""), size_key(k[0])))

    # ---- header block (same layout as the header of your application sheets)
    def common(key, default=""):
        vals = [(x["hdr"].get(key) or "").strip() for x in sources]
        norm = {re.sub(r"[^A-Z0-9]", "", v.upper()) for v in vals}
        return vals[0] if all(vals) and len(norm) == 1 else default

    jobs = list(dict.fromkeys(x["job"] for x in sources if x["job"]))
    machines = [x["machine"] + (f" (x{x['machines']})" if x.get("machines", 1) > 1 else "") for x in sources if x["machine"]]
    today = dt.date.today().strftime("%d/%m/%Y")
    company = next((x["hdr"]["company"] for x in sources if x["hdr"].get("company")), "COMBINED FASTENER ORDER LIST")
    hfont = lambda sz=12: Font(name="Times New Roman", bold=True, size=sz)

    def hcell(rng, text, font, horizontal="left", fill=None):
        ws.merge_cells(rng)
        first = ws[rng.split(":")[0]]
        first.value = text; first.font = font
        first.alignment = Alignment(horizontal=horizontal, vertical="center", wrap_text=True)
        for row in ws[rng]:
            for c in row:
                c.border = box
                if fill: c.fill = fill

    hcell("A1:H1", company, Font(name="Arial Black", bold=True, size=22), "center", PatternFill("solid", fgColor="EB6E19"))
    hcell("A2:H2", "BILL OF MATERIALS FASTNER (COMBINED ORDER LIST)", Font(name="Arial Black", size=16), "center")
    hcell("A3:D3", "JOB NO: - " + ", ".join(jobs), hfont())
    hcell("E3:H3", "REVISION NO: - " + (common("rev") or "R0"), hfont())
    mtext = "; ".join(machines)
    hcell("A4:D4", "MACHINE: - " + mtext, hfont(10))
    hcell("E4:H4", "PREPARED BY: - " + common("prepared"), hfont())
    hcell("A5:D5", "DT. OF MAKE: - " + today, hfont())
    hcell("E5:H5", "CHECKED BY: - " + common("checked"), hfont())
    hcell("A6:D6", "DT. OF PRINT: - " + today, hfont())
    hcell("E6:H6", "APPROVED BY: - " + common("approved"), hfont())
    ws.row_dimensions[1].height = 33.75; ws.row_dimensions[2].height = 31.5
    for rr in (3, 5, 6):
        ws.row_dimensions[rr].height = 15.75
    ws.row_dimensions[4].height = max(15.75, 13.5 * (-(-len("MACHINE: - " + mtext) // 62)) + 2)

    ws["A7"] = "Spare allowance %"; ws["A7"].font = bold
    ws["C7"] = spare; ws["C7"].number_format = "0.0%"; ws["C7"].font = blue; ws["C7"].fill = yel; ws["C7"].border = box
    ws["D7"] = "<- edit (e.g. 5% = 0.05). Order Qty = Total Qty + spare, rounded up"; ws["D7"].font = ital

    HR = 9
    for i, h in enumerate(["SR.NO", "DESCRIPTION", "SIZE", "LENGTH (mm)", "TENSILE / MAKE", "TOTAL QTY", "ORDER QTY"], 1):
        c = ws.cell(HR, i, h); c.font = bold; c.fill = grey; c.border = box
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    st = {"r": HR + 1, "sr": 1}
    sec = {}

    def section(title):
        r = st["r"]
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        ws.cell(r, 1, title).font = bold
        for j in range(1, 8):
            ws.cell(r, j).border = box; ws.cell(r, j).fill = lgrey
        st["r"] += 1

    def line(desc, size, length, grade, parts):
        r = st["r"]
        for j, v in enumerate([st["sr"], desc, size, length, grade], 1):
            ws.cell(r, j, v)
        ws.cell(r, 6, "=" + "+".join(parts) if parts else 0)
        ws.cell(r, 7, f"=ROUNDUP(F{r}*(1+$C$7),0)")
        for j in range(1, 8):
            c = ws.cell(r, j); c.font = bold if j >= 6 else norm; c.border = box
            c.alignment = Alignment(horizontal="left" if j == 2 else "center")
        st["r"] += 1; st["sr"] += 1

    def subtotal(name, a, b):
        r = st["r"]
        ws.cell(r, 2, "SUB-TOTAL " + name)
        for col in "FG":
            ws[f"{col}{r}"] = f"=SUM({col}{a}:{col}{b})"
        for j in range(1, 8):
            c = ws.cell(r, j); c.font = bold; c.border = box; c.fill = lgrey
            c.alignment = Alignment(horizontal="left" if j == 2 else "center")
        sec[name] = r; st["r"] += 1

    # ---- A. bolts
    section("A. BOLTS"); a = st["r"]
    for typ, size, length, grade in uniq_bolts():
        r = st["r"]
        parts = [f'SUMIFS({rng(s,"D")},{rng(s,"A")},$B{r},{rng(s,"B")},$C{r},{rng(s,"C")},$D{r},{rng(s,"J")},$E{r})*{s["tab"]}!$L$1' for s in tabs]
        line(typ, size, length, grade, parts)
    subtotal("BOLTS", a, st["r"] - 1)

    # ---- B-D nuts / washers (matched by size)
    def items(title, name, field, col, desc):
        section(title); a = st["r"]
        for size, grade in uniq_items(field):
            r = st["r"]
            extra = (lambda s_: f',{rng(s_,"J")},$E{r}') if moc else (lambda s_: "")
            parts = [f'SUMIFS({rng(s,col)},{rng(s,"B")},$C{r}{extra(s)})*{s["tab"]}!$L$1' for s in tabs]
            line(desc, size, "-", grade if moc else "-", parts)
        subtotal(name, a, st["r"] - 1)

    items("B. HEX NUTS", "NUTS", "nut", "E", "HEX NUT")
    items("C. PLAIN WASHERS", "PLAIN WASHERS", "plain", "F", "PLAIN WASHER")
    items("D. BIFURCATED SPRING WASHERS", "SPRING WASHERS", "spring", "G", "BIFURCATED SPRING WASHER")

    # ---- final comparison
    r = st["r"] + 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    ws.cell(r, 1, "FINAL QTY COMPARISON - COMBINED LIST vs SUM OF SOURCE FILES").font = bold
    for j in range(1, 9):
        ws.cell(r, j).fill = grey
    r += 1
    for j, h in ((2, "ITEM"), (6, "COMBINED LIST"), (7, "SOURCE FILES"), (8, "DIFFERENCE")):
        c = ws.cell(r, j, h); c.font = bold; c.border = box; c.alignment = Alignment(horizontal="center", wrap_text=True)
    r += 1; c0 = r
    for name, col in (("BOLTS", "D"), ("NUTS", "E"), ("PLAIN WASHERS", "F"), ("SPRING WASHERS", "G")):
        ws.cell(r, 2, name)
        ws.cell(r, 6, f"=F{sec[name]}")
        ws.cell(r, 7, "=" + "+".join(f"SUM({rng(s,col)})*{s['tab']}!$L$1" for s in tabs))
        ws.cell(r, 8, f"=F{r}-G{r}")
        r += 1
    ws.cell(r, 2, "TOTAL (ALL ITEMS)")
    for col in "FGH":
        ws[f"{col}{r}"] = f"=SUM({col}{c0}:{col}{r-1})"
    for rr in range(c0, r + 1):
        for j in (2, 6, 7, 8):
            c = ws.cell(rr, j); c.border = box; c.font = bold if rr == r else norm
            c.alignment = Alignment(horizontal="left" if j == 2 else "center")
    ws.conditional_formatting.add(f"H{c0}:H{r}", CellIsRule(operator="notEqual", formula=["0"], fill=org))

    # ---- notes / checks
    r += 2
    ws.cell(r, 1, "Files counted:").font = bold; r += 1
    for s in sources:
        d = s["printed"].strftime("%d/%m/%Y") if s["printed"] else "n/a"
        ws.cell(r, 1, f"  {s['name']}  |  x{s.get('machines', 1)} machine(s)  |  {s['job'] or '-'}  |  {s['machine'] or '-'}  |  printed {d}  |  tab {s['tab']}").font = norm; r += 1
    for s in sources:
        for n in s["notes"]:
            ws.cell(r, 1, f"NOTE ({s['name']}): {n}").font = norm; r += 1
        if s["other_sheets"]:
            ws.cell(r, 1, f"NOTE ({s['name']}): other sheet(s) {s['other_sheets']} ignored").font = norm; r += 1
        for x in s["rows"]:
            if x["nut"] > x["bolt"] and x["bolt"] > 0:
                ws.cell(r, 1, f"CHECK ({s['name']} row {x['src_row']}): {x['type']} {x['size']} x {x['length']} has bolt qty {x['bolt']:g} but nut qty {x['nut']:g}").font = norm; r += 1
    for s in IGNORED:
        ws.cell(r, 1, f"IGNORED: {s['name']} ({s['why']})").font = bold; r += 1
    if moc:
        ws.cell(r, 1, "NOTE: nuts and washers are listed by size AND by the material (MOC) of the bolt they go with (shown in the TENSILE / MAKE column). Bolts of different grades are on separate lines.").font = bold; r += 1
    elif len({x["grade"] for x in allrows}) > 1:
        ws.cell(r, 1, "NOTE: bolts of different grades/material (" + ", ".join(sorted({x["grade"] for x in allrows})) + ") are kept on separate lines. Nut and washer material is not stated in the source files, so they are combined by size only - check whether stainless bolts need stainless nuts/washers.").font = bold; r += 1
    ws.cell(r, 1, ("Nuts/washers take the material of their bolt. " if moc else "Nut/washer grade is not in the source files and is shown as a dash. ") + "Bolts match on type + size + length + grade; nuts and washers on " + ("size + bolt material." if moc else "size.")).font = norm

    for col, w in zip("ABCDEFGH", [8, 30, 8, 12, 17, 13, 13, 13]):
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = "portrait"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = f"{HR}:{HR}"
    wb.save(out_path)


# --------------------------------------------------------------------- main ---
IGNORED = []


def collect(inputs, out_path):
    files = []
    for p in inputs:
        if os.path.isdir(p):
            files += glob.glob(os.path.join(p, "*.xlsx"))
        else:
            files.append(p)
    out_abs = os.path.abspath(out_path)
    keep = []
    for f in sorted(set(files)):
        b = os.path.basename(f)
        if b.startswith("~$") or os.path.abspath(f) == out_abs or b.upper().startswith("COMBINED"):
            continue
        keep.append(f)
    return keep


def run(inputs, out, spare=0.0, keep_all=False, log=print, moc=False, counts=None):
    """Combine the given files/folders into `out`. Returns (counted, ignored) or None."""
    del IGNORED[:]
    files = collect(inputs, out)
    if not files:
        log("No .xlsx files found."); return None
    srcs = []
    for f in files:
        s = read_file(f)
        if not s:
            IGNORED.append(dict(name=os.path.basename(f), why="no BOM table with a 'BOLT QTY' heading found"))
        else:
            srcs.append(s)
    counts = {os.path.basename(k).lower(): v for k, v in (counts or {}).items()}
    for s in srcs:                          # each sheet = ONE machine; multiply by number of machines
        s["machines"] = max(1, int(counts.get(s["name"].lower(), 1)))
    if not keep_all:                        # keep only the latest print of each machine
        best = {}
        for s in srcs:
            k = re.sub(r"[^A-Z0-9]", "", (s["job"] + " " + s["machine"]).upper()) or s["name"]
            cur = best.get(k)
            if cur is None or (s["printed"] or dt.date.min) > (cur["printed"] or dt.date.min):
                if cur is not None:
                    IGNORED.append(dict(name=cur["name"], why="older version of the same machine"))
                best[k] = s
            else:
                IGNORED.append(dict(name=s["name"], why="older version of the same machine"))
        srcs = [s for s in srcs if s in best.values()]
    if not srcs:
        log("Nothing to combine."); return None
    build(srcs, out, spare, moc)
    log("Counted:")
    for s in srcs:
        log(f"  {s['name']}  |  x{s['machines']} machine(s)  |  {s['job']}  |  {s['machine'][:40]}  |  {len(s['rows'])} lines")
    for s in IGNORED:
        log(f"  IGNORED {s['name']} - {s['why']}")
    for s in srcs:
        for n in s["notes"]:
            log(f"  NOTE ({s['name']}): {n}")
        for x in s["rows"]:
            if x["bolt"] > 0 and x["nut"] > x["bolt"]:
                log(f"  CHECK ({s['name']} row {x['src_row']}): {x['type']} {x['size']} x {x['length']} bolt qty {x['bolt']:g}, nut qty {x['nut']:g}")
    log(f"Saved: {out}")
    return srcs, list(IGNORED)


def main():
    ap = argparse.ArgumentParser(description="Combine fastener BOM Excel files into one order list.")
    ap.add_argument("inputs", nargs="*", help="Excel files or folders (default: folder of this script)")
    ap.add_argument("-o", "--output", default=None, help="output file name")
    ap.add_argument("--spare", type=float, default=0.0, help="spare allowance, e.g. 0.05 for 5%%")
    ap.add_argument("--qty", action="append", default=[], metavar="FILE=N", help="number of machines for a file (each sheet is ONE machine), e.g. --qty P_95_DUST_COLLECTOR_FASTENER_BOM.xlsx=3")
    ap.add_argument("--moc", action="store_true", help="list nuts/washers by size AND by the material (MOC) of their bolt")
    ap.add_argument("--keep-all", action="store_true", help="count every file, even older versions of the same machine")
    a = ap.parse_args()
    here = os.path.dirname(os.path.abspath(__file__))
    interactive = not a.inputs
    out = a.output or os.path.join(here if interactive else os.getcwd(), OUT_DEFAULT)
    res = run(a.inputs or [here], out, a.spare, a.keep_all, moc=a.moc, counts=dict((q.rsplit("=", 1)[0], int(q.rsplit("=", 1)[1])) for q in a.qty))
    if interactive and sys.stdin and sys.stdin.isatty():
        input("\nPress Enter to close...")
    return 0 if res else 1


if __name__ == "__main__":
    sys.exit(main())
