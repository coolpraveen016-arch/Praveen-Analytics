"""Delivery Transit Analysis (D+0): 1) generate reports from raw CSVs, 2) compare two periods."""
import io, re, hmac, datetime, warnings
import pandas as pd
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as L
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

NAME = "Name of the Division"
DRR = "D+0 (Delivered+Returned+Redirected)"
HEAD = ["Received", "Invoiced", "Invoiced %", "D+0 Delivered", "D+0 Delivered %",
        "D+0 Redirected", "D+0 Redirected %", "D+0 Returned", "D+0 Returned %",
        DRR, DRR + " (Received) %", DRR + " (Invoiced) %"]
PCT = {2, 4, 6, 8, 10, 11}              # positions in HEAD that are percentages
COMP_HEAD = ["Received Count Difference", "Invoiced % Increase or Decrease",
             "D+0 Delivered % Increase or Decrease", "D+0 Redirected % Increase or Decrease",
             "D+0 Returned % Increase or Decrease",
             DRR + " (Received) % Increase or Decrease", DRR + " (Invoiced) % Increase or Decrease"]
FMT_HEAD = ["0.00%" if i in PCT else "#,##0" for i in range(12)]
FMT_COMP = ["+#,##0;-#,##0;0"] + ["+0.00%;-0.00%;0.00%"] * 6
PERIOD = re.compile(r"\d{1,2}\.\d{1,2}\.\d{4}\s*to\s*\d{1,2}\.\d{1,2}\.\d{4}", re.I)
RAW_COLS = ["Region Name", "Received", "Same Day Invoiced", "D0 Delivered", "D0 Redirected", "D0 Returned"]
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
GREEN, YELLOW = PatternFill("solid", fgColor="92D050"), PatternFill("solid", fgColor="FFFF00")
SIDE = Side(style="thin")
BOX = Border(left=SIDE, right=SIDE, top=SIDE, bottom=SIDE)


def to_num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(re.sub(r"[,\s%]", "", str(v)))
    except ValueError:
        return 0.0


def sd(a, b):
    return a / b if b else 0.0


def norm(x):
    return re.sub(r"\s+", "", str(x)).lower()


def metrics(c):
    rec, inv, dl, rd, rt = c
    drr = dl + rd + rt
    return [rec, inv, sd(inv, rec), dl, sd(dl, rec), rd, sd(rd, rec), rt, sd(rt, rec),
            drr, sd(drr, rec), sd(drr, inv)]


# ---------- Excel writing ----------
def write_block(ws, col0, title, heads, table, fmts, r0=1, colors=None):
    """One table: title row at r0, headers at r0+1, data below. Last table row = Total (yellow).
    colors = (title fill, header fill, total fill) to change the look (default: green title, yellow total)."""
    tf, hf, tt = colors if colors else (GREEN, None, YELLOW)
    if colors:
        for col in range(col0, col0 + len(heads)):
            ws.cell(r0, col).border = BOX
    ws.merge_cells(start_row=r0, start_column=col0, end_row=r0, end_column=col0 + len(heads) - 1)
    c = ws.cell(r0, col0, title)
    if tf:
        c.fill = tf
    c.font = Font(name="Calibri", bold=True)
    c.alignment = Alignment(horizontal="center", vertical="center")
    for j, h in enumerate(heads):
        c = ws.cell(r0 + 1, col0 + j, h)
        c.font, c.border = Font(name="Calibri", bold=True), BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if hf:
            c.fill = hf
    for k, row in enumerate(table):
        last = k == len(table) - 1
        for j, v in enumerate(row):
            c = ws.cell(r0 + 2 + k, col0 + j, v)
            c.border, c.font = BOX, Font(name="Calibri", bold=last)
            if last:
                c.fill = tt
            if fmts[j]:
                c.number_format = fmts[j]
    ws.row_dimensions[r0 + 1].height = 80


def report_table(rows):
    return [[i + 1 if r[0] != "Total" else "", r[0]] + r[1] for i, r in enumerate(rows)]


def build_report_sheet(ws, blocks):
    """blocks = [(title, rows)] stacked one below the other."""
    r0 = 1
    for title, rows in blocks:
        write_block(ws, 1, title, ["S.No.", NAME] + HEAD, report_table(rows), [None, None] + FMT_HEAD, r0)
        r0 += len(rows) + 3
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 7, 30
    for col in range(3, 15):
        ws.column_dimensions[L(col)].width = 14
    ws.freeze_panes = "C1"


def build_comparison_sheet(ws, blocks):
    """blocks = [(title1, title2, title_comp, rows)] stacked one below the other."""
    r0 = 1
    for t1, t2, tc, rows in blocks:
        write_block(ws, 1, t1, [NAME] + HEAD, [[r[0]] + r[1] for r in rows], [None] + FMT_HEAD, r0)
        write_block(ws, 15, t2, [NAME] + HEAD, [[r[0]] + r[2] for r in rows], [None] + FMT_HEAD, r0)
        write_block(ws, 29, tc, [NAME] + COMP_HEAD, [[r[0]] + r[3] for r in rows], [None] + FMT_COMP, r0)
        r0 += len(rows) + 3
    for col in range(1, 37):
        ws.column_dimensions[L(col)].width = 26 if col in (1, 15, 29) else 13
    ws.column_dimensions["N"].width = ws.column_dimensions["AB"].width = 3
    ws.freeze_panes = "B1"


def to_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------- 1) Generate reports from raw CSVs ----------
def read_raw(f):
    """Uploaded raw file -> {region: [Received, Invoiced, Delivered, Redirected, Returned]} (file order)."""
    data = io.BytesIO(f.getvalue())
    df = pd.read_csv(data) if f.name.lower().endswith(".csv") else pd.read_excel(data)
    miss = [c for c in RAW_COLS if c not in df.columns]
    if miss:
        raise ValueError(f"{f.name}: these columns are missing: " + ", ".join(miss))
    df["Region Name"] = df["Region Name"].astype(str).str.split().str.join(" ")
    for c in RAW_COLS[1:]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    g = df.groupby("Region Name", sort=False)[RAW_COLS[1:]].sum()
    return {n: [float(x) for x in v] for n, v in g.iterrows()}


def add_dicts(ds):
    out = {}
    for d in ds:
        for k, v in d.items():
            out[k] = [a + b for a, b in zip(out.get(k, [0.0] * 5), v)]
    return out


def sub_dicts(a, b):
    out = {k: [x - y for x, y in zip(v, b.get(k, [0.0] * 5))] for k, v in a.items()}
    for k, v in b.items():
        if k not in a:
            out[k] = [-x for x in v]
    return out


def to_rows(d):
    tot = [sum(c[i] for c in d.values()) for i in range(5)]
    return [(n, metrics(c)) for n, c in d.items()] + [("Total", metrics(tot))]


def make_reports(jobs, d1, d2):
    """jobs = [(sheet_name, report_name, [all-offices dicts], [BO dicts])]."""
    wb = Workbook()
    wb.remove(wb.active)
    previews = {}
    for sheet, rname, all_d, bo_d in jobs:
        a = add_dicts(all_d)
        scopes = [("All Offices", a)]
        if bo_d:
            b = add_dicts(bo_d)
            scopes += [("BOs", b), ("Excluding BOs", sub_dicts(a, b))]
        blocks = [(f"Delivery Transit Analysis {rname}- {s} -{d1:%d.%m.%Y} to {d2:%d.%m.%Y}", to_rows(d))
                  for s, d in scopes]
        build_report_sheet(wb.create_sheet(sheet), blocks)
        previews[sheet] = [(t, pd.DataFrame(report_table(r), columns=["S.No.", NAME] + HEAD)) for t, r in blocks]
    return to_bytes(wb), previews


# ---------- 1b) NDC / DC office-wise reports ----------
OFFICE_HEAD = ["S.No.", "Name of the Office", "Division"]


def read_offices(f):
    """Raw NDC/DC file -> ([(office, division, [5 counts])] in file order, set of Office Types)."""
    data = io.BytesIO(f.getvalue())
    df = pd.read_csv(data) if f.name.lower().endswith(".csv") else pd.read_excel(data)
    miss = [c for c in ["Office Name"] + RAW_COLS[1:] if c not in df.columns]
    if miss:
        raise ValueError(f"{f.name}: these columns are missing: " + ", ".join(miss))
    types = {str(t).strip().upper() for t in df["Office Type"].dropna()} if "Office Type" in df.columns else set()
    if "Division Name" not in df.columns:
        df["Division Name"] = ""
    df["Office Name"] = df["Office Name"].astype(str).str.split().str.join(" ")
    df["Division Name"] = df["Division Name"].fillna("").astype(str).str.split().str.join(" ")
    for c in RAW_COLS[1:]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    g = df.groupby("Office Name", sort=False).agg({"Division Name": "first", **{c: "sum" for c in RAW_COLS[1:]}})
    return [(n, r["Division Name"], [float(r[c]) for c in RAW_COLS[1:]]) for n, r in g.iterrows()], types


def make_office_reports(jobs, d1, d2):
    """jobs = [(sheet_name, label, offices)] -> (workbook bytes, previews)."""
    wb = Workbook()
    wb.remove(wb.active)
    previews = {}
    for sheet, label, offices in jobs:
        title = f"Delivery Transit Analysis {label} -{d1:%d.%m.%Y} to {d2:%d.%m.%Y}"
        tot = [sum(o[2][i] for o in offices) for i in range(5)]
        table = ([[i + 1, n, dv] + metrics(c) for i, (n, dv, c) in enumerate(offices)]
                 + [["", "Total", ""] + metrics(tot)])
        ws = wb.create_sheet(sheet)
        write_block(ws, 1, title, OFFICE_HEAD + HEAD, table, [None] * 3 + FMT_HEAD)
        ws.column_dimensions["A"].width = 7
        ws.column_dimensions["B"].width = ws.column_dimensions["C"].width = 30
        for col in range(4, 16):
            ws.column_dimensions[L(col)].width = 14
        ws.freeze_panes = "C1"
        previews[sheet] = [(title, pd.DataFrame(table, columns=OFFICE_HEAD + HEAD))]
    return to_bytes(wb), previews


# ---------- 1c) Day-wise comparison (DCs / NDCs picked out of full all-offices files) ----------
ALL_OFFICES = "All offices"
GROUPS = {"DCs (DC / IDC)": re.compile(r"\bI?DC\b", re.I), "NDCs": re.compile(r"\bNDC\b", re.I),
          "NDCs + DCs": re.compile(r"\b(?:NDC|I?DC)\b", re.I)}
TOTAL_LABEL = "HQR"
BLUE, CREAM = PatternFill("solid", fgColor="DDEBF7"), PatternFill("solid", fgColor="FFF2CC")
GOOD, BAD = PatternFill("solid", fgColor="C6EFCE"), PatternFill("solid", fgColor="FFC7CE")


def pick_group(offices, rx):
    return {" ".join(n.lower().split()): (n, dv, c) for n, dv, c in offices if rx.search(n)}


# every column of the Redirection comparison can be used to sort (row = office, division, counts day 1, counts day 2)
DAY_KEYS = {"Later date - Redirection %": lambda r: sd(r[3][3], r[3][0]),
            "% Inc/Dec": lambda r: sd(r[3][3], r[3][0]) - sd(r[2][3], r[2][0]),
            "Earlier date - Redirection %": lambda r: sd(r[2][3], r[2][0]),
            "Division Name": lambda r: r[1].lower(), "Office Name": lambda r: r[0].lower()}
for _lab, _i in (("Received", 0), ("Same Day Invoiced", 1), ("Delivered", 2), ("Redirected", 3), ("Returned", 4)):
    DAY_KEYS[f"Earlier date - {_lab}"] = (lambda i: lambda r: r[2][i])(_i)
    DAY_KEYS[f"Later date - {_lab}"] = (lambda i: lambda r: r[3][i])(_i)
DAY_SORT = list(DAY_KEYS) + ["File order"]


def day_compare(g1, g2, sort="% Inc/Dec", desc=False):
    """-> (rows sorted by the chosen column, total). row = (office, division, counts_day1, counts_day2)."""
    zero = (None, "", [0.0] * 5)
    rows = []
    for k in list(g2) + [k for k in g1 if k not in g2]:
        a, b = g1.get(k, zero), g2.get(k, zero)
        div = re.sub(r"\s*division\s*$", "", b[1] or a[1], flags=re.I)
        rows.append((b[0] or a[0], div, a[2], b[2]))
    if sort in DAY_KEYS:
        rows.sort(key=DAY_KEYS[sort], reverse=desc)
    total = tuple([sum(r[i][k] for r in rows) for k in range(5)] for i in (2, 3))
    return rows, total


def day_table(rows, total, detailed):
    idx, heads = ([0, 1, 2, 3, 4], ["Received", "Same Day Invoiced", "Delivered", "Redirected", "Returned"]) \
        if detailed else ([0, 3], ["Received", "Redirected"])
    heads = heads + ["Redirection %"]
    table = []
    lines = [(i + 1, d, n, a, b) for i, (n, d, a, b) in enumerate(rows)] + [("", "Total", TOTAL_LABEL, *total)]
    for sno, div, name, a, b in lines:
        p1, p2 = sd(a[3], a[0]), sd(b[3], b[0])
        table.append([sno, div, name] + [a[j] for j in idx] + [p1] + [b[j] for j in idx] + [p2] + [p2 - p1])
    return heads, table


def write_day_sheet(ws, title, d1, d2, heads, table):
    n = len(heads)
    b1, b2, last = 4, 4 + n, 4 + 2 * n

    def put(r, col, v, fill=None, bold=False, size=11, fmt=None, color=None):
        c = ws.cell(r, col, v)
        c.border, c.font = BOX, Font(name="Calibri", bold=bold, size=size, color=color)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if fill:
            c.fill = fill
        if fmt:
            c.number_format = fmt

    put(1, 1, title, bold=True, size=18)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    for col, d, fill in ((b1, d1, BLUE), (b2, d2, CREAM)):
        put(1, col, f"{d:%d.%m.%Y}", fill, True, 16)
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + n - 1)
    put(1, last, "", GOOD)
    for j, h in enumerate(["S.No.", "Division Name", "Office Name"]):
        put(2, 1 + j, h, YELLOW, True)
    for b, fill in ((b1, BLUE), (b2, CREAM)):
        for j, h in enumerate(heads):
            put(2, b + j, h, fill, True)
    put(2, last, "% Inc/Dec", BAD, True, color="C00000")
    for k, row in enumerate(table):
        r, is_total = 3 + k, k == len(table) - 1
        for j, v in enumerate(row):
            col = j + 1
            fill = YELLOW if is_total else (BLUE if b1 <= col < b2 else CREAM if b2 <= col < last else None)
            fmt = "0.00%" if col in (b1 + n - 1, b2 + n - 1, last) else ("0" if col >= b1 else None)
            color = None
            if col == last:
                fill, color = (GOOD, "006100") if v < 0 else (BAD, "9C0006") if v > 0 else (fill, None)
            put(r, col, v, fill, is_total, fmt=fmt, color=color)
    ws.row_dimensions[1].height = ws.row_dimensions[2].height = 38
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 7, 24, 26
    for col in range(4, last + 1):
        ws.column_dimensions[L(col)].width = 13
    ws.freeze_panes = "D3"


def day_workbook(title, d1, d2, rows, total):
    wb = Workbook()
    wb.remove(wb.active)
    for name, detailed in (("Summary", False), ("Detailed", True)):
        heads, table = day_table(rows, total, detailed)
        write_day_sheet(wb.create_sheet(name), title, d1, d2, heads, table)
    return to_bytes(wb)


# ---------- 1c-2) The 26 offices (H.O. / S.O. list) and the Missent comparison layout ----------
OFFICES_26 = ["UPPAL H.O", "Sangareddy H.O", "C.B.I.T S.O", "Chitrapuri Colony S.O.", "Golconda S.O",
              "Hydershahkote S.O", "Amberpet S.O", "Hayatnagar S.O", "Hyderguda S.O", "Kanchanbagh S.O",
              "Kattedan I.E. S.O", "P and T Colony (Gaddiannaram) S.O", "Ragannaguda X Road S.O",
              "Rajendranagar S.O", "Rama Krishnapuram S.O", "S.V.P.N.P.A. S.O", "Saroornagar S.O",
              "Vaishalinagar S.O", "Bolarum S.O", "Chandanagar S.O", "Ecil S.O", "Ghatkesar S.O",
              "Malkajgiri S.O", "Miyapur S.O", "Ramakrishna Puram S.O", "Sainikpuri S.O"]
LIST_GROUP = "26 Offices (list below)"
FORMATS = ["Redirection - % on Received (Summary + Detailed sheets)",
           "Missent - % on Invoiced (one sheet, as in the 26 offices sample)"]
# every column of the Missent comparison can be used to sort (row = office, [inv1, red1, %1, inv2, red2, %2, change])
MISSENT_KEYS = {"Later date - %Missent": lambda r: r[1][5], "Increase/Decrease": lambda r: r[1][6],
                "Earlier date - %Missent": lambda r: r[1][2], "Office name (A-Z)": lambda r: r[0].lower(),
                "Earlier date - Same Day Invoiced": lambda r: r[1][0], "Later date - Same Day Invoiced": lambda r: r[1][3],
                "Earlier date - D0 Redirected": lambda r: r[1][1], "Later date - D0 Redirected": lambda r: r[1][4]}
MISSENT_SORT = list(MISSENT_KEYS) + ["List order (as in the sample)"]
PINK, KHAKI = PatternFill("solid", fgColor="F8D7DA"), PatternFill("solid", fgColor="EAF1DD")


def okey(n):
    """Office name -> matching key: ignores case, dots and extra spaces ('S.O.' = 'S.O'), keeps the word breaks."""
    return " ".join(re.sub(r"[^a-z0-9 ]", "", str(n).lower()).split())


def pick_list(offices, names):
    """Offices of a given list, kept in list order -> ({key: (name, division, counts)}, [names not found])."""
    have = {}
    for n, dv, c in offices:
        have.setdefault(okey(n), (n, dv, c))
    out, missing = {}, []
    for nm in names:
        k = okey(nm)
        if k in out:
            continue
        if k in have:
            out[k] = have[k]
        else:
            out[k] = (nm, "", [0.0] * 5)
            missing.append(nm)
    return out, missing


def missent_rows(g1, g2, sort, desc=False):
    """-> (rows, total); row = (office, [invoiced1, redirected1, %missent1, invoiced2, redirected2, %missent2, change])."""
    zero = (None, "", [0.0] * 5)
    rows = []
    for k in list(g1) + [k for k in g2 if k not in g1]:
        a, b = g1.get(k, zero), g2.get(k, zero)
        i1, r1, i2, r2 = a[2][1], a[2][3], b[2][1], b[2][3]
        p1, p2 = sd(r1, i1), sd(r2, i2)
        rows.append((b[0] or a[0], [i1, r1, p1, i2, r2, p2, p2 - p1]))
    if sort in MISSENT_KEYS:
        rows.sort(key=MISSENT_KEYS[sort], reverse=desc)
    i1, r1 = sum(r[1][0] for r in rows), sum(r[1][1] for r in rows)
    i2, r2 = sum(r[1][3] for r in rows), sum(r[1][4] for r in rows)
    p1, p2 = sd(r1, i1), sd(r2, i2)
    return rows, ("Total", [i1, r1, p1, i2, r2, p2, p2 - p1])


def write_missent_sheet(ws, title, lab1, lab2, rows, total):
    def put(r, col, v, fill=None, bold=False, fmt=None, color=None, size=11, h="center"):
        c = ws.cell(r, col, v)
        c.border, c.font = BOX, Font(name="Times New Roman", bold=bold, size=size, color=color)
        c.alignment = Alignment(horizontal=h, vertical="center", wrap_text=True)
        if fill:
            c.fill = fill
        if fmt:
            c.number_format = fmt

    for col in range(1, 10):
        put(1, col, title if col == 1 else None, None, True, size=14)
    ws.merge_cells("A1:I1")
    for col, h in ((1, "S.no"), (2, "Office Name"), (9, "Increase/ Decrease")):
        put(2, col, h, None, True)
        put(3, col, None)
        ws.merge_cells(start_row=2, start_column=col, end_row=3, end_column=col)
    for col0, lab, fill in ((3, lab1, PINK), (6, lab2, KHAKI)):
        for k, h in enumerate(("Same Day Invoiced", "D0 Redirected", "%Missent")):
            put(2, col0 + k, lab if k == 0 else None, fill, True, size=12)
            put(3, col0 + k, h, fill, True)
        ws.merge_cells(start_row=2, start_column=col0, end_row=2, end_column=col0 + 2)
    for k, (name, vals) in enumerate(rows + [total]):
        is_total, r = k == len(rows), 4 + k
        put(r, 1, "Total" if is_total else k + 1, None, is_total)
        put(r, 2, "" if is_total else name, None, is_total, h="center")
        if is_total:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        for j, v in enumerate(vals):
            col = 3 + j
            fill = PINK if col <= 5 else KHAKI if col <= 8 else None
            color = None
            if col == 9:
                color = "FF0000" if v > 1e-9 else "00B050" if v < -1e-9 else None
            put(r, col, v, fill, is_total, "0.00%" if col in (5, 8, 9) else "0", color)
    ws.row_dimensions[1].height, ws.row_dimensions[2].height, ws.row_dimensions[3].height = 26, 32, 36
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 7, 38
    for col in "CDEFGHI":
        ws.column_dimensions[col].width = 14
    ws.freeze_panes = "C4"


def missent_workbook(title, lab1, lab2, rows, total):
    wb = Workbook()
    ws = wb.active
    ws.title = "Missent Comparison"
    write_missent_sheet(ws, title, lab1, lab2, rows, total)
    return to_bytes(wb)


# ---------- 1d) HQ D+0 reports (Division / Sub Division / Office level, from Office Level exports) ----------
LEVELS = {"Division-wise": "Division", "Sub Division-wise": "Sub Division", "Office-wise": "Office"}
LEVEL_PARENTS = {"Division": [], "Sub Division": ["Division"], "Office": ["Division", "Sub Division"]}
LEVEL_SHORT = {"Division": "Div", "Sub Division": "Sub Div", "Office": "Office"}
LEVEL_TITLE = {"Division": "", "Sub Division": "Sub Division wise - ", "Office": "Office wise - "}
HQ_FMT = ["#,##0", "#,##0", "0.00%", "#,##0", "0.00%", "#,##0", "0.00%", "#,##0", "0.00%", "0.00%", "#,##0", "0.00%"]
SORT_OPTIONS = {"Name (Division / Sub Division / Office)": -1, "Received": 0, "Invoiced": 1, "Invoiced %": 2,
                "D+0 Delivered": 3, "D+0 Delivered %": 4, "D+0 Redirected": 5, "D+0 Redirected %": 6,
                "D+0 Returned": 7, "D+0 Returned %": 8, "D+0 (Delivered+Returned+Redirected) %": 9,
                "Return + Redirection": 10, "Return + Redirection %": 11}
SORT_DEFAULT = "Return + Redirection %"
ORDERS = ["Ascending (low to high)", "Descending (high to low)"]


def clean(x):
    return " ".join(str(x).split()) if pd.notna(x) else ""


def read_hq(f):
    """Office Level export -> list of {id, div, sub, name, c=[5 counts]}."""
    data = io.BytesIO(f.getvalue())
    df = pd.read_csv(data) if f.name.lower().endswith(".csv") else pd.read_excel(data)
    miss = [c for c in ["Division Name", "Office Name"] + RAW_COLS[1:] if c not in df.columns]
    if miss:
        raise ValueError(f"{f.name}: these columns are missing: {', '.join(miss)}. "
                         "Please upload the raw export from the portal.")
    if "Sub Division Name" not in df.columns:
        df["Sub Division Name"] = ""
        rank = 0                                   # Division Level export
    elif (df["Office Name"] == df["Sub Division Name"]).all():
        rank = 1                                   # Sub Division Level export
    elif (df["Office Name"] == df["Division Name"]).all():
        rank = 0
    else:
        rank = 2                                   # Office Level export
    for c in RAW_COLS[1:]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    rows = []
    for i, r in enumerate(df.to_dict("records")):
        div, sub, name = clean(r["Division Name"]), clean(r["Sub Division Name"]), clean(r["Office Name"])
        oid = str(r["office_id"]) if "office_id" in r and pd.notna(r["office_id"]) else f"{div}|{sub}|{name}|{i}"
        rows.append({"id": oid, "div": div, "sub": sub, "name": name, "c": [float(r[c]) for c in RAW_COLS[1:]],
                     "ot": clean(r.get("Office Type", "")),
                     "pt": [clean(r[c]) for c in ("Product Type", "Product Code", "Product Category") if c in r]})
    return rows, rank


def hq_aggregate(rows, level):
    """-> {key: [display name, [parent names], counts]}"""
    out = {}
    for r in rows:
        if level == "Division":
            key, name, par = r["div"], r["div"], []
        elif level == "Sub Division":
            sub = r["sub"] or f"{r['div']} (no sub division)"
            key, name, par = (r["div"], sub), sub, [r["div"]]
        else:
            key, name, par = r["id"], r["name"], [r["div"], r["sub"]]
        if key in out:
            out[key][2] = [a + b for a, b in zip(out[key][2], r["c"])]
        else:
            out[key] = [name, par, list(r["c"])]
    return out


def hq_add(ds):
    out = {}
    for d in ds:
        for k, v in d.items():
            if k in out:
                out[k][2] = [a + b for a, b in zip(out[k][2], v[2])]
            else:
                out[k] = [v[0], v[1], list(v[2])]
    return out


def hq_sub(a, b):
    out = {k: [v[0], v[1], [x - y for x, y in zip(v[2], b[k][2] if k in b else [0.0] * 5)]] for k, v in a.items()}
    for k, v in b.items():
        if k not in a:
            out[k] = [v[0], v[1], [-x for x in v[2]]]
    return out


def hq_block(title, level, d, recv, sort=11, desc=False):
    """One table. recv=True -> all % on Received, False -> all % on Invoiced. Sorted by Return+Redirection %."""
    on = "On received" if recv else "On invoiced"
    den = (lambda c: c[0]) if recv else (lambda c: c[1])
    items = [v for v in d.values() if any(v[2])]
    items.sort(key=(lambda v: v[0].lower()) if sort < 0 else (lambda v: hq_metrics(v[2], recv)[sort]), reverse=desc)
    npar = len(LEVEL_PARENTS[level])

    def line(sno, name, par, c):
        dn, rr = den(c), c[3] + c[4]
        return ([sno, name] + par + [c[0], c[1], sd(c[1], c[0]), c[2], sd(c[2], dn), c[3], sd(c[3], dn),
                c[4], sd(c[4], dn), sd(c[2] + rr, dn), rr, sd(rr, dn)])

    table = [line(i + 1, v[0], v[1], v[2]) for i, v in enumerate(items)]
    table.append(line("", "Total", [""] * npar, [sum(v[2][k] for v in items) for k in range(5)]))
    heads = (["S.No.", f"Name of the {level}"] + LEVEL_PARENTS[level] +
             ["Received", "Invoiced", "Invoiced %", "D+0 Delivered", f"D+0 Delivered %\n({on})",
              "D+0 Redirected", f"D+0 Redirected %\n({on})", "D+0 Returned", f"D+0 Returned %\n({on})",
              f"D+0 (Delivered+Returned+Redirected) \n({on})", "Return + Redirection", "Return + Redirection\n%"])
    return title, heads, table, [None] * (2 + npar) + HQ_FMT


SHORT_PROD = {"All Products": "AllProd", "Speed Letter": "SpLetter"}


def hq_sheet_name(prefix, product, level, recv, multi_level, both):
    lv = f" - {LEVEL_SHORT[level]}" if multi_level else ""
    bs = (" (Rcvd)" if recv else " (Inv)") if both else ""
    name = prefix + product + lv + bs
    if len(name) > 31:                                             # Excel allows 31 characters only
        lv = f" {LEVEL_SHORT[level].replace(' ', '')}" if multi_level else ""
        bs = (" (R)" if recv else " (I)") if both else ""
        name = prefix + product + lv + bs
    if len(name) > 31:
        name = prefix + SHORT_PROD.get(product, product) + lv + bs
    return name[:31]


def add_hq_report_sheets(wb, jobs, levels, bases, period, sort=11, desc=False, prefix=""):
    """Writes HQ report sheets into wb. jobs = [(sheet, report name, [All Offices row-lists], [BO row-lists],
    file level rank 0/1/2)]; bases = [True (received), False (invoiced)]. Returns (previews, notes)."""
    previews, notes = {}, []
    need = {"Division": 0, "Sub Division": 1, "Office": 2}
    label = {"Division": "any export", "Sub Division": "a Sub Division Level or Office Level export",
             "Office": "an Office Level export"}
    for sheet, rname, all_f, bo_f, rank in jobs:
        for level in levels:
            if need[level] > rank:
                notes.append(f"{rname}: {level}-wise report skipped - it needs {label[level]}.")
                continue
            a = hq_add([hq_aggregate(r, level) for r in all_f])
            scopes = [("All Offices", a)]
            if bo_f:
                b = hq_add([hq_aggregate(r, level) for r in bo_f])
                scopes += [("BOs", b), ("Excluding BOs", hq_sub(a, b))]
            for recv in bases:
                blocks = [hq_block(f"Delivery Transit Analysis {rname}- {LEVEL_TITLE[level]}{sc} -{period}",
                                   level, d, recv, sort, desc) for sc, d in scopes]
                name = hq_sheet_name(prefix, sheet, level, recv, len(levels) > 1, len(bases) > 1)
                ws, r0, npar = wb.create_sheet(name), 1, len(LEVEL_PARENTS[level])
                for title, heads, table, fmts in blocks:
                    write_block(ws, 1, title, heads, table, fmts, r0)
                    r0 += len(table) + 3
                ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 7, 34
                for col in range(3, 3 + npar):
                    ws.column_dimensions[L(col)].width = 30
                for col in range(3 + npar, 15 + npar):
                    ws.column_dimensions[L(col)].width = 14
                ws.freeze_panes = "C1"
                previews[ws.title] = [(t, pd.DataFrame(tb, columns=[h.replace("\n", " ") for h in hd]), fm)
                                      for t, hd, tb, fm in blocks]
    return previews, notes


def make_hq_reports(jobs, levels, bases, d1, d2, sort=11, desc=False):
    wb = Workbook()
    wb.remove(wb.active)
    previews, notes = add_hq_report_sheets(wb, jobs, levels, bases, f"{d1:%d.%m.%Y} to {d2:%d.%m.%Y}", sort, desc)
    if not previews:
        raise ValueError(" ".join(notes) or "Nothing to make.")
    return to_bytes(wb), previews, notes


def range_text(a, b):
    """17.11.2026 when a period is a single day, else '10.11.2026 to 16.11.2026'."""
    return f"{a:%d.%m.%Y}" if a == b else f"{a:%d.%m.%Y} to {b:%d.%m.%Y}"


def period_text_1(p1, p2):
    if (p2[0] - p1[1]).days == 1:                                  # back-to-back periods -> one range
        return range_text(p1[0], p2[1])
    return f"{range_text(*p1)} + {range_text(*p2)}"


def period_text(p1, p2):
    if (p2[0] - p1[1]).days == 1:                                  # back-to-back periods -> one range
        return f"{p1[0]:%d.%m.%Y} to {p2[1]:%d.%m.%Y}"
    return f"{p1[0]:%d.%m.%Y} to {p1[1]:%d.%m.%Y} + {p2[0]:%d.%m.%Y} to {p2[1]:%d.%m.%Y}"


# ---------- 1e) HQ D+0 comparison: every column as 1st Period | 2nd Period | Comparison ----------
DIRN = [0, 0, 1, 0, 1, 0, -1, 0, -1, 1, 0, -1]     # +1 higher is better, -1 lower is better, 0 neutral
CHG = {"#,##0": "+#,##0;-#,##0;0", "0.00%": "+0.00%;-0.00%;0.00%"}
TRIO_FMT = HQ_FMT + HQ_FMT + [CHG[f] for f in HQ_FMT]      # block 1, block 2, comparison block
FMT_PY = {"#,##0": "{:,.0f}", "0.00%": "{:.2%}", CHG["#,##0"]: "{:+,.0f}", CHG["0.00%"]: "{:+.2%}"}
GREY = PatternFill("solid", fgColor="E7E6E6")
HQ_GROUPS = [("All Products", "All Products", ["ap_all"], ["ap_bo"], 1),
             ("Speed Letter", "Speed Post Document", ["sl_all"], ["sl_bo"], 1),
             ("Parcels", "Consolidated Parcels", ["sp_all", "rp_all"], ["sp_bo", "rp_bo"], 2)]


def hq_metrics(c, recv):
    dn, rr = (c[0] if recv else c[1]), c[3] + c[4]
    return [c[0], c[1], sd(c[1], c[0]), c[2], sd(c[2], dn), c[3], sd(c[3], dn), c[4], sd(c[4], dn),
            sd(c[2] + rr, dn), rr, sd(rr, dn)]


def trio_heads(on):
    return ["Received", "Invoiced", "Invoiced %", "D+0 Delivered", f"D+0 Delivered %\n({on})",
            "D+0 Redirected", f"D+0 Redirected %\n({on})", "D+0 Returned", f"D+0 Returned %\n({on})",
            f"D+0 (Delivered+Returned+Redirected)\n({on})", "Return + Redirection",
            f"Return + Redirection %\n({on})"]


def hq_scopes(all_f, bo_f, level):
    a = hq_add([hq_aggregate(r, level) for r in all_f])
    out = [("All Offices", a)]
    if bo_f:
        b = hq_add([hq_aggregate(r, level) for r in bo_f])
        out += [("BOs", b), ("Excluding BOs", hq_sub(a, b))]
    return out


def trio_table(level, d1, d2, recv, sort=11, desc=False, on=1):
    """Rows sorted by the chosen column (on: 0 = 1st period, 1 = 2nd period, 2 = comparison); last row = Total."""
    items = []
    for k in list(d2) + [k for k in d1 if k not in d2]:
        src = d2[k] if k in d2 else d1[k]
        c1, c2 = (d1[k][2] if k in d1 else [0.0] * 5), (d2[k][2] if k in d2 else [0.0] * 5)
        if any(c1) or any(c2):
            items.append((src[0], src[1], c1, c2))
    def key(t):
        if sort < 0:
            return t[0].lower()
        a, b = hq_metrics(t[2], recv)[sort], hq_metrics(t[3], recv)[sort]
        return (a, b, b - a)[on]

    items.sort(key=key, reverse=desc)

    def line(sno, name, par, c1, c2):
        m1, m2 = hq_metrics(c1, recv), hq_metrics(c2, recv)
        return [sno, name] + par + m1 + m2 + [round(y - x, 4) for x, y in zip(m1, m2)]   # 4 decimals = 2 decimals in %

    npar = len(LEVEL_PARENTS[level])
    table = [line(i + 1, *it) for i, it in enumerate(items)]
    table.append(line("", "Total", [""] * npar, [sum(t[2][k] for t in items) for k in range(5)],
                      [sum(t[3][k] for t in items) for k in range(5)]))
    return ["S.No.", f"Name of the {level}"] + LEVEL_PARENTS[level], table


def cell_put(ws, r, col, v, fill=None, bold=False, fmt=None, color=None):
    c = ws.cell(r, col, v)
    c.border, c.font = BOX, Font(name="Calibri", bold=bold, color=color)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    return c


SAGE = PatternFill("solid", fgColor="E9EEDC")
P1_TINT, P2_TINT = PatternFill("solid", fgColor="FFFFCC"), PatternFill("solid", fgColor="F4F7EC")


def write_trio(ws, r0, title, name_heads, groups, table, tops, fmts=None, dirn=None, colors=None):
    """Row r0 = title, r0+1 = Period 1 / Period 2 / comparison labels (with dates), r0+2 = metric names.
    Columns: names | Period 1 metrics | Period 2 metrics | comparison of every metric."""
    fmts, dirn = fmts or TRIO_FMT, dirn or DIRN
    tf, hf, tt = colors if colors else (GREEN, None, YELLOW)
    npar, nm = len(name_heads), len(groups)
    ncols = npar + 3 * nm
    for col in range(1, ncols + 1):
        cell_put(ws, r0, col, title if col == 1 else None, tf, True)
    ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=ncols)
    for j, h in enumerate(name_heads):
        cell_put(ws, r0 + 1, j + 1, h, hf, True)
        cell_put(ws, r0 + 2, j + 1, None, hf)
        ws.merge_cells(start_row=r0 + 1, start_column=j + 1, end_row=r0 + 2, end_column=j + 1)
    fills = (YELLOW, SAGE, None)
    for b in range(3):
        c0 = npar + 1 + b * nm
        for k, h in enumerate(groups):
            cell_put(ws, r0 + 1, c0 + k, tops[b] if k == 0 else None, fills[b], True)
            cell_put(ws, r0 + 2, c0 + k, h if b < 2 else h.replace("\n", " ") + " Comparison", hf or fills[b], True)
        ws.merge_cells(start_row=r0 + 1, start_column=c0, end_row=r0 + 1, end_column=c0 + nm - 1)
    for k, row in enumerate(table):
        last = k == len(table) - 1
        for j, v in enumerate(row):
            fill = tt if last else None
            fmt = color = None
            if j >= npar:
                b, g = divmod(j - npar, nm)
                fmt = fmts[j - npar]
                if not last:
                    fill = (P1_TINT, P2_TINT, None)[b]
                if b == 2 and dirn[g] and abs(v) > 1e-9:
                    fill, color = (GOOD, "006100") if v * dirn[g] > 0 else (BAD, "9C0006")
            c = cell_put(ws, r0 + 3 + k, j + 1, v, fill, last, fmt, color)
            if 0 < j < npar:
                c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[r0 + 1].height = 24
    ws.row_dimensions[r0 + 2].height = 100


def add_hq_comparison_sheets(wb, jobs, levels, bases, labels, ranges, sort=11, desc=False, on=1, prefix=""):
    """jobs = [(sheet, report name, all1, bo1, all2, bo2, rank)]; labels = names of the two compared periods;
    ranges = date text of the two periods (shown at the top of each block). Returns (previews, notes)."""
    previews, notes = {}, []
    need = {"Division": 0, "Sub Division": 1, "Office": 2}
    label = {"Division": "any export", "Sub Division": "a Sub Division Level or Office Level export",
             "Office": "an Office Level export"}
    for sheet, rname, a1, b1, a2, b2, rank in jobs:
        if bool(b1) != bool(b2):
            notes.append(f"{rname}: BOs file given for one of the compared periods only - "
                         "BOs / Excluding BOs tables skipped.")
        for level in levels:
            if need[level] > rank:
                notes.append(f"{rname}: {level}-wise report skipped - it needs {label[level]}.")
                continue
            s1, s2 = dict(hq_scopes(a1, b1, level)), dict(hq_scopes(a2, b2, level))
            scopes = [n for n in s1 if n in s2]
            for recv in bases:
                groups = trio_heads("On received" if recv else "On invoiced")
                name = hq_sheet_name(prefix, sheet, level, recv, len(levels) > 1, len(bases) > 1)
                ws, r0, blocks = wb.create_sheet(name), 1, []
                for sc in scopes:
                    title = (f"Delivery Transit Analysis {rname}- {LEVEL_TITLE[level]}{sc} - "
                             f"{labels[0]} {ranges[0]} vs {labels[1]} {ranges[1]}")
                    tops = (f"{labels[0]} : {ranges[0]}", f"{labels[1]} : {ranges[1]}", f"{labels[0]} Vs {labels[1]}")
                    nh, table = trio_table(level, s1[sc], s2[sc], recv, sort, desc, on)
                    write_trio(ws, r0, title, nh, groups, table, tops)
                    r0 += len(table) + 4
                    flat = [g.replace(chr(10), " ") for g in groups]
                    cols = (nh + [f"{labels[0]} - {g}" for g in flat] + [f"{labels[1]} - {g}" for g in flat]
                            + [f"{g} Comparison" for g in flat])
                    blocks.append((title, pd.DataFrame(table, columns=cols), [None] * len(nh) + TRIO_FMT))
                ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 7, 34
                npar = len(LEVEL_PARENTS[level])
                for col in range(3, 3 + npar):
                    ws.column_dimensions[L(col)].width = 30
                for col in range(3 + npar, 3 + npar + 36):
                    ws.column_dimensions[L(col)].width = 14
                ws.freeze_panes = "C1"
                previews[ws.title] = blocks
    return previews, notes


def make_hq_workbook(P, D, levels, bases, sort=11, desc=False, on=1, groups=None, one_day=False):
    """P = {1: .., 2: .., 3: ..} period data from hq_read_period ({} if none); D = {k: (from, to)}.
    Sheet groups, in this order: each period's report, Period 2 vs Period 3 comparison, Period 2 + 3 addition
    (no comparison), then Period 1 compared with the added periods (or with Period 2 / Period 3 alone)."""
    wb = Workbook()
    wb.remove(wb.active)
    previews, notes = {}, []
    names = {g[0]: g[1] for g in (groups or HQ_GROUPS)}
    txt = (lambda t: range_text(t[0], t[1])) if one_day else (lambda t: f"{t[0]:%d.%m.%Y} to {t[1]:%d.%m.%Y}")
    ptxt = period_text_1 if one_day else period_text
    have = [k for k in (1, 2, 3) if P.get(k)]

    def keep(res):
        previews.update(res[0])
        notes.extend(n for n in res[1] if n not in notes)

    def in_both(pa, pb, what):
        for sh in names:
            if (sh in pa) != (sh in pb):
                notes.append(f"{names[sh]}: files are needed for both ({what}) - skipped in that comparison.")
        return [sh for sh in names if sh in pa and sh in pb]

    def cjobs(pa, pb, what):
        out = []
        for sh in in_both(pa, pb, what):
            x, y = pa[sh], pb[sh]
            out.append((sh, x[0], x[1], x[2], y[1], y[2], min(x[3], y[3])))
        return out

    for k in have:                                                   # 1-3) every period on its own
        jobs = [(sh, v[0], v[1], v[2], v[3]) for sh, v in P[k].items()]
        keep(add_hq_report_sheets(wb, jobs, levels, bases, txt(D[k]), sort, desc, f"P{k} " if len(have) > 1 else ""))
    added = None
    if P.get(2) and P.get(3):
        keep(add_hq_comparison_sheets(wb, cjobs(P[2], P[3], "Period 2 and Period 3"), levels, bases,
                                      ("Period 2", "Period 3"), (txt(D[2]), txt(D[3])),
                                      sort, desc, on, "P2vP3 "))     # 4) Period 2 vs Period 3
        added = {}
        for sh in in_both(P[2], P[3], "Period 2 and Period 3"):      # 5) Period 2 + Period 3
            x, y = P[2][sh], P[3][sh]
            if bool(x[2]) != bool(y[2]):
                notes.append(f"{x[0]}: BOs file given for one period only - no BOs tables in the addition.")
            added[sh] = (x[0], x[1] + y[1], (x[2] + y[2]) if (x[2] and y[2]) else [], min(x[3], y[3]))
        keep(add_hq_report_sheets(wb, [(sh, *v) for sh, v in added.items()], levels, bases,
                                  ptxt(D[2], D[3]), sort, desc, "P2+P3 "))
    if P.get(1):                                                     # 6) Period 1 vs (Period 2 + 3, or 2, or 3)
        late = None
        if added is not None:
            late, lab, pre, rng = added, "Period 2+3", "P1v(P2+P3) ", ptxt(D[2], D[3])
        elif P.get(2) or P.get(3):
            k = 2 if P.get(2) else 3
            late, lab, pre, rng = P[k], f"Period {k}", f"P1vP{k} ", txt(D[k])
        if late:
            keep(add_hq_comparison_sheets(wb, cjobs(P[1], late, f"Period 1 and {lab}"), levels, bases,
                                          ("Period 1", lab), (txt(D[1]), rng),
                                          sort, desc, on, pre))
    if not previews:
        raise ValueError(" ".join(notes) or "Nothing to make.")
    return to_bytes(wb), previews, notes


# ---------- 1f) WhatsApp texts for NDCs / DCs / 24 (Speed Post) from the daily Excel ----------
TEXT_KINDS = {
    "ndc": dict(head="*NDCs* Delivery Performance dated", who="NDCs", target="Daily Target", overall=True,
                close="Divisions are requested to improve delivery performance in low-performing Offices "
                      "and take action to curtail Return and Redirection"),
    "dc": dict(head="*DCs* Delivery Performance dated", who="DCs", target="Daily Target", overall=True,
               close="Divisions are requested to improve delivery performance in low-performing Offices "
                     "and take action to curtail Return and Redirection"),
    "24": dict(head="*_24 Speed Post_ at DCs/NDCs* Delivery Performance dated", who="NDCs/DCs",
               target="Successful Daily Target", overall=False,
               close="Divisions are requested to improve delivery performance in low-performing Offices "
                     "and take action to curtail Return and Redirection"),
}


def pct2(v):
    """Fraction -> percent rounded to 2 decimals, half up (shows like Excel does: 0.85425 -> 85.43)."""
    return Decimal(repr(round(float(v) * 100, 8))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def num_pct(v):
    return pct2(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def find_sheet(wb, name):
    for n in wb.sheetnames:
        if " ".join(n.lower().split()) == name:
            return wb[n]
    raise ValueError(f"Sheet '{name}' not found in the Excel file.")


def parse_sections(rows):
    """Finds every '... Delivery Performance report dated ...' table on a sheet.
    -> [{kind, title, items: [(office, {role: Decimal %})], total: {role: Decimal %}}]"""
    secs, i = [], 0
    while i < len(rows) - 1:
        title = rows[i][1] if len(rows[i]) > 1 else None
        if not (isinstance(title, str) and "delivery performance" in title.lower()):
            i += 1
            continue
        roles = {}
        for j, h in enumerate(rows[i + 1]):
            t = norm(h) if h is not None else ""
            if t.startswith("%") and "successfuldelivery" in t:
                roles.setdefault("succ", j)
            elif t == "%overalldelivery":
                roles.setdefault("overall", j)
            elif t.startswith("missent") and t.endswith("%"):
                roles.setdefault("redir", j)          # 'Redirections' in the text = Missent %
            elif t.startswith("return") and t.endswith("%"):
                roles.setdefault("ret", j)
        items, total, k = [], {}, i + 2
        while k < len(rows):
            r = rows[k]
            name = r[1] if len(r) > 1 else None
            if not isinstance(name, str) or not name.strip():
                break
            vals = {role: num_pct(r[j]) for role, j in roles.items() if j < len(r)}
            if "overal" in name.lower():              # 'HQR Overal Performance'
                total = vals
                k += 1
                break
            items.append((" ".join(name.split()), vals))
            k += 1
        t = title.strip().lower()
        kind = "ndc" if t.startswith("ndc") else "dc" if t.startswith("dc") else "24" if t.startswith("24") else "other"
        secs.append({"kind": kind, "title": title, "items": items, "total": total})
        i = k
    return secs


def read_text_workbook(data):
    """-> {'ndc': section, 'dc': section, '24': section} (missing ones are left out)."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        out = {}
        for sheet in ("morning report", "24 morning report"):
            try:
                ws = find_sheet(wb, sheet)
            except ValueError:
                continue
            for sec in parse_sections([list(r) for r in ws.iter_rows(values_only=True)]):
                out.setdefault(sec["kind"], sec)
    return out


def report_date(title, fallback):
    m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", title or "")
    try:
        d = datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else fallback
    except ValueError:
        d = fallback
    return f"{d:%d.%m.%Y} ({d:%A})"


def make_text(kind, sec, fallback_date, target, mark, redir, ret):
    """WhatsApp text for one section. mark = 'successful delivery below', redir / ret = 'above' limits (in %)."""
    cfg, g = TEXT_KINDS[kind], (lambda x: f"{x:g}")
    for role in ("succ", "redir", "ret"):
        if not any(v.get(role) is not None for _, v in sec["items"]):
            raise ValueError(f"column for '{role}' not found in the {cfg['who']} table")

    def lines(role, test):
        hit = [(n, v[role]) for n, v in sec["items"] if v.get(role) is not None and test(v[role])]
        hit.sort(key=lambda t: t[1], reverse=True)
        return "\n".join(f"* {n}\t{p}%" for n, p in hit) or "* None"

    show = lambda role: f"{sec['total'][role]}%" if sec["total"].get(role) is not None else "N/A"
    out = [f"{cfg['head']} *{sec.get('date_text') or report_date(sec['title'], fallback_date)}*", "",
           f"{cfg['target']} : {g(target)}%", f"* Successful Delivery: *{show('succ')}*"]
    if cfg["overall"]:
        out.append(f"* Overall Delivery: *{show('overall')}*")
    out += ["", f"*{cfg['who']} with Successful Delivery below {g(mark)}% are*",
            lines("succ", lambda p: p < Decimal(str(mark))), "",
            f"*{cfg['who']} with Redirections above {g(redir)}%*", lines("redir", lambda p: p > Decimal(str(redir))), "",
            f"*{cfg['who']} with Returns above {g(ret)}%*", lines("ret", lambda p: p > Decimal(str(ret))), "",
            cfg["close"]]
    return "\n".join(out)


# ---------- 1g) DSS App (Delivery Mobile App Usage) report ----------
DSS_SORT = ["Name (A-Z)", "Period 1 Mobile Usage", "Period 2 Mobile Usage", "% Difference",
            "Period 1 PDM article count", "Period 2 PDM article count"]
LAVENDER, PEACH = PatternFill("solid", fgColor="DDA0DD"), PatternFill("solid", fgColor="F8CBAD")


def read_dss(f):
    """Mobile App Usage export (office level) -> (list of {id, div, sub, name, c=[PDM, DSS]}, level rank 0/1/2)."""
    data = io.BytesIO(f.getvalue())
    df = pd.read_csv(data) if f.name.lower().endswith(".csv") else pd.read_excel(data)
    miss = [c for c in ["division-name", "office_name", "total_pdm_art_count", "total_dss_art_count"]
            if c not in df.columns]
    if miss:
        raise ValueError(f"{f.name}: these columns are missing: {', '.join(miss)}. "
                         "Please upload the Delivery Mobile App Usage export.")
    if "sub-division-name" not in df.columns:
        df["sub-division-name"] = ""
    df = df[~df["office_name"].astype(str).str.strip().str.lower().str.startswith("summary")].copy()
    for c in ("total_pdm_art_count", "total_dss_art_count"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    rows = []
    for i, r in enumerate(df.to_dict("records")):
        div, sub, name = clean(r["division-name"]), clean(r["sub-division-name"]), clean(r["office_name"])
        oid = str(r["office_id"]) if "office_id" in r and pd.notna(r["office_id"]) else f"{div}|{sub}|{name}|{i}"
        rows.append({"id": oid, "div": div, "sub": sub, "name": name,
                     "c": [float(r["total_pdm_art_count"]), float(r["total_dss_art_count"])]})
    if not rows:
        raise ValueError(f"{f.name}: no data rows found.")
    if all(r["sub"] == "" for r in rows) or all(r["name"] == r["div"] for r in rows):
        rank = 0                                           # Division Level export
    elif all(r["name"] == r["sub"] for r in rows):
        rank = 1                                           # Sub Division Level export
    else:
        rank = 2                                           # Office Level export
    return rows, rank


def dss_aggregate(rows, level):
    out = {}
    for r in rows:
        if level == "Division":
            key, name, par = r["div"], r["div"], []
        elif level == "Sub Division":
            key, name, par = (r["div"], r["sub"]), r["sub"], [r["div"]]
        else:
            key, name, par = r["id"], r["name"], [r["div"], r["sub"]]
        if key in out:
            out[key][2] = [a + b for a, b in zip(out[key][2], r["c"])]
        else:
            out[key] = [name, par, list(r["c"])]
    return out


def dss_table(d1, d2, hide_zero, sort, desc):
    """-> (rows, total). row = (name, parents, c1, c2, usage1, usage2, difference); c = [PDM, DSS]."""
    rows = []
    for k in list(d1) + [k for k in d2 if k not in d1]:
        a, b = d1.get(k), d2.get(k)
        src = b or a
        c1, c2 = (a[2] if a else [0.0, 0.0]), (b[2] if b else [0.0, 0.0])
        if hide_zero and not any(c1) and not any(c2):
            continue
        u1, u2 = sd(c1[1], c1[0]), sd(c2[1], c2[0])
        rows.append((src[0], src[1], c1, c2, u1, u2, u2 - u1))
    keys = {"Name (A-Z)": lambda r: r[0].lower(), "Period 1 Mobile Usage": lambda r: r[4],
            "Period 2 Mobile Usage": lambda r: r[5], "% Difference": lambda r: r[6],
            "Period 1 PDM article count": lambda r: r[2][0], "Period 2 PDM article count": lambda r: r[3][0]}
    rows.sort(key=keys[sort], reverse=desc)
    t1, t2 = [sum(r[2][i] for r in rows) for i in (0, 1)], [sum(r[3][i] for r in rows) for i in (0, 1)]
    u1, u2 = sd(t1[1], t1[0]), sd(t2[1], t2[0])
    return rows, ("Total", [""] * (len(rows[0][1]) if rows else 0), t1, t2, u1, u2, u2 - u1)


def dss_values(r):
    return [r[2][0], r[2][1], r[4], r[3][0], r[3][1], r[5], r[6]]


def write_dss_sheet(ws, level, label1, label2, rows, total):
    npar = len(LEVEL_PARENTS[level])
    n0 = 1 + npar                                          # name + parent columns
    b1, b2, last = n0 + 1, n0 + 4, n0 + 7
    for j, h in enumerate([f"Name of the {level}"] + LEVEL_PARENTS[level]):
        cell_put(ws, 1, j + 1, h, LAVENDER, True)
        cell_put(ws, 2, j + 1, None, LAVENDER)
        ws.merge_cells(start_row=1, start_column=j + 1, end_row=2, end_column=j + 1)
    for col, lab in ((b1, label1), (b2, label2)):
        for k in range(3):
            cell_put(ws, 1, col + k, lab if k == 0 else None, LAVENDER, True)
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + 2)
        for k, h in enumerate(("Total PDM article count", "Total DSS article count", "Mobile Usage")):
            cell_put(ws, 2, col + k, h, PEACH, True)
    cell_put(ws, 1, last, "% Difference", LAVENDER, True)
    cell_put(ws, 2, last, None, LAVENDER)
    ws.merge_cells(start_row=1, start_column=last, end_row=2, end_column=last)
    for k, r in enumerate(rows + [total]):
        is_total, row = k == len(rows), 3 + k
        fill = YELLOW if is_total else None
        c = cell_put(ws, row, 1, r[0], fill, is_total)
        c.alignment = Alignment(horizontal="center" if is_total else "left", vertical="center")
        for j, p in enumerate(r[1]):
            c = cell_put(ws, row, 2 + j, p, fill, is_total)
            c.alignment = Alignment(horizontal="left", vertical="center")
        for j, v in enumerate(dss_values(r)):
            col = b1 + j
            color = None
            if col == last:
                color = "FF0000" if v < -1e-9 else "00B050" if v > 1e-9 else None
            cell_put(ws, row, col, v, fill, is_total, "0.00%" if col in (b1 + 2, b2 + 2, last) else "0", color)
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 32, 50
    ws.column_dimensions["A"].width = 36
    for col in range(2, 2 + npar):
        ws.column_dimensions[L(col)].width = 30
    for col in range(b1, last + 1):
        ws.column_dimensions[L(col)].width = 17
    ws.freeze_panes = ws.cell(3, 2)



def write_dss_single_sheet(ws, level, label, rows, total):
    """One-day DSS report with optional previous-day usage and day-on-day change."""
    npar = len(LEVEL_PARENTS[level])
    n0 = 1 + npar
    first = n0 + 1
    last = n0 + 6
    title_fill = PatternFill("solid", fgColor="FFFF00")
    header_fill = PatternFill("solid", fgColor="BDD7EE")
    low_fill = PatternFill("solid", fgColor="F4CCCC")
    up_fill = PatternFill("solid", fgColor="C6EFCE")
    total_fill = PatternFill("solid", fgColor="92D050")

    headers = ([f"Name of the {level}"] + LEVEL_PARENTS[level]
               + ["Total PDMS Invoiced count", "Total DSS Invoiced count",
                  "% of Mobile Usage", "Previous day's %",
                  "Increase/decrease"])
    for col, heading in enumerate(headers, 1):
        cell_put(ws, 1, col, heading, header_fill, True)
    # Merge the report title above the column headers.
    ws.insert_rows(1)
    title = cell_put(ws, 1, 1, f"Delivery Mobile App Usage Report dated {label}",
                     title_fill, True)
    title.font = Font(name="Calibri", bold=True, size=14, color="000000")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.row_dimensions[1].height = 30

    # Column headings are now on row 2.
    for col, heading in enumerate(headers, 1):
        c = cell_put(ws, 2, col, heading, header_fill, True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, r in enumerate(rows + [total]):
        is_total = idx == len(rows)
        row_num = 3 + idx
        base_fill = total_fill if is_total else None
        name, parents, counts, prev_usage, change = r
        vals = [name] + parents + [counts[0], counts[1], sd(counts[1], counts[0]),
                                  prev_usage, change]
        for col, value in enumerate(vals, 1):
            fill = base_fill
            color = None
            fmt = "0"
            if col == n0 + 3:  # current mobile usage
                fmt = "0.00%"
                if not is_total and value is not None and value < 0.95:
                    fill, color = low_fill, "C00000"
            elif col == n0 + 4:  # previous day's usage
                fmt = "0.00%"
            elif col == n0 + 5:  # day-on-day difference
                fmt = "0.00%"
                if not is_total and value is not None:
                    if value < -1e-9:
                        fill, color = low_fill, "C00000"
                    elif value > 1e-9:
                        fill, color = up_fill, "008000"
            c = cell_put(ws, row_num, col, value, fill, is_total, fmt, color)
            c.alignment = Alignment(horizontal="center" if col <= n0 else "right",
                                    vertical="center")

    ws.row_dimensions[2].height = 48
    ws.column_dimensions["A"].width = 36
    for col in range(2, 2 + npar):
        ws.column_dimensions[L(col)].width = 30
    for col in range(n0 + 1, last + 1):
        ws.column_dimensions[L(col)].width = 20
    ws.freeze_panes = ws.cell(3, 2)

def make_dss_single_report(rows, rank, levels, label, hide_zero, sort, desc,
                           previous_rows=None, previous_rank=None, previous_label="Previous day"):
    """Build a one-day DSS workbook with optional previous-day usage comparison."""
    wb = Workbook()
    wb.remove(wb.active)
    previews, notes = {}, []
    need = {"Division": 0, "Sub Division": 1, "Office": 2}
    previous_rows = previous_rows or []
    for level in levels:
        required_rank = need[level]
        if required_rank > rank or (previous_rows and required_rank > (previous_rank or 0)):
            notes.append(f"{level}-wise report skipped - the current and previous-day files must contain {level.lower()}-level data.")
            continue
        current = dss_aggregate(rows, level)
        previous = dss_aggregate(previous_rows, level) if previous_rows else {}
        items = []
        for key, item in current.items():
            if hide_zero and not any(item[2]):
                continue
            prev = previous.get(key)
            prev_usage = sd(prev[2][1], prev[2][0]) if prev else None
            usage = sd(item[2][1], item[2][0])
            change = usage - prev_usage if prev_usage is not None else None
            items.append((item[0], item[1], item[2], prev_usage, change))

        sort_keys = {
            "Name (A-Z)": lambda r: r[0].lower(),
            "Period 1 Mobile Usage": lambda r: sd(r[2][1], r[2][0]),
            "Period 2 Mobile Usage": lambda r: sd(r[2][1], r[2][0]),
            "% Difference": lambda r: r[4] if r[4] is not None else -float("inf"),
            "Period 1 PDM article count": lambda r: r[2][0],
            "Period 2 PDM article count": lambda r: r[2][0],
        }
        items.sort(key=sort_keys.get(sort, sort_keys["Name (A-Z)"]), reverse=desc)
        total_counts = [sum(item[2][i] for item in items) for i in (0, 1)]
        total_usage = sd(total_counts[1], total_counts[0])
        prev_counts = [sum(v[2][i] for v in previous.values()) for i in (0, 1)] if previous_rows else [0, 0]
        total_prev_usage = sd(prev_counts[1], prev_counts[0]) if previous_rows else None
        total_change = total_usage - total_prev_usage if total_prev_usage is not None else None
        total = ("Total", [""] * len(LEVEL_PARENTS[level]), total_counts,
                 total_prev_usage, total_change)

        ws = wb.create_sheet(f"DSS App - {level}")
        write_dss_single_sheet(ws, level, label, items, total)
        cols = ([f"Name of the {level}"] + LEVEL_PARENTS[level]
                + [f"{label} - Total PDMS Invoiced count",
                   f"{label} - Total DSS Invoiced count",
                   f"{label} - % of Mobile Usage",
                   f"{previous_label} - Previous day's %",
                   "Increase/decrease"])
        preview_rows = [
            [name] + parents + [counts[0], counts[1], sd(counts[1], counts[0]), prev, change]
            for name, parents, counts, prev, change in items + [total]
        ]
        previews[level] = pd.DataFrame(preview_rows, columns=cols)
    if not previews:
        raise ValueError(" ".join(notes) or "No report could be generated for the selected level.")
    return to_bytes(wb), previews, notes

def make_dss_report(rows1, rank1, rows2, rank2, levels, lab1, lab2, hide_zero, sort, desc):
    wb = Workbook()
    wb.remove(wb.active)
    previews, notes = {}, []
    need = {"Division": 0, "Sub Division": 1, "Office": 2}
    # Every COD workbook must include a Division-wise summary, regardless of
    # whether the user selected Division-wise, Sub Division-wise or Office-wise.
    report_levels = list(dict.fromkeys(["Division"] + list(levels)))
    for level in report_levels:
        if need[level] > min(rank1, rank2):
            notes.append(f"{level}-wise report skipped - it needs a "
                         f"{'Sub Division Level or Office Level' if level == 'Sub Division' else 'Office Level'} export.")
            continue
        r, total = dss_table(dss_aggregate(rows1, level), dss_aggregate(rows2, level), hide_zero, sort, desc)
        ws = wb.create_sheet(f"DSS App - {level}")
        write_dss_sheet(ws, level, lab1, lab2, r, total)
        ws.insert_rows(1)
        title_cell = cell_put(
            ws, 1, 1,
            f"Delivery Mobile App Usage Report comparison: {lab1} vs {lab2}",
            PatternFill("solid", fgColor="DDA0DD"), True
        )
        title_cell.font = Font(name="Calibri", bold=True, size=14, color="7030A0")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ws.max_column)
        ws.row_dimensions[1].height = 30
        cols = ([f"Name of the {level}"] + LEVEL_PARENTS[level]
                + [f"{lab} - {h}" for lab in (lab1, lab2) for h in ("Total PDM article count", "Total DSS article count", "Mobile Usage")]
                + ["% Difference"])
        previews[level] = pd.DataFrame([[x[0]] + x[1] + dss_values(x) for x in r + [total]], columns=cols)
    if not previews:
        raise ValueError(" ".join(notes))
    return to_bytes(wb), previews, notes


# ---------- 1h) COD Collection report (cash vs digital COD transactions) ----------
COD_HEADS = ["Sum of COD Cash Count", "Sum of COD Digital Count", "Sum of Total COD Count", "% of Digital Transactions"]
COD_PARENTS = {"Division": [], "Sub Division": ["Division"], "Office": ["Division", "Sub Division"]}
COD_SORT = ["Difference", "% of Digital Transactions", "Name (A-Z)", "COD Cash Count", "COD Digital Count",
            "Total COD Count"]


def read_cod(f):
    """COD Collection export -> (list of {id, div, sub, name, c=[cash, digital, total]}, level rank 0/1/2)."""
    data = io.BytesIO(f.getvalue())
    df = pd.read_csv(data) if f.name.lower().endswith(".csv") else pd.read_excel(data)
    counts = ["COD Cash Count", "COD Digital Count", "Total COD Count"]
    miss = [c for c in ["Division Name"] + counts if c not in df.columns]
    if miss:
        raise ValueError(f"{f.name}: these columns are missing: {', '.join(miss)}. "
                         "Please upload the COD Collection Performance export.")
    for c in ("Sub Division Name", "Office Name"):
        if c not in df.columns:
            df[c] = ""
    for c in counts:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    blank = lambda x: (x.isna() | (x.astype(str).str.strip() == "")).all()
    off_blank, sub_blank = blank(df["Office Name"]), blank(df["Sub Division Name"])
    rows = []
    for i, r in enumerate(df.to_dict("records")):
        div, sub, name = clean(r["Division Name"]), clean(r["Sub Division Name"]), clean(r["Office Name"])
        try:
            oid = str(int(float(r["Office ID"])))
        except (KeyError, TypeError, ValueError):
            oid = f"{div}|{sub}|{name}"
        rows.append({"id": oid, "div": div, "sub": sub, "name": name or sub or div,
                     "c": [float(r[c]) for c in counts]})
    if not rows:
        raise ValueError(f"{f.name}: no data rows found.")
    if (off_blank and sub_blank) or (not off_blank and all(r["name"] == r["div"] for r in rows)):
        rank = 0                                           # Division Level export
    elif off_blank or all(r["name"] == r["sub"] for r in rows):
        rank = 1                                           # Sub Division Level export
    else:
        rank = 2                                           # Office Level export
    return rows, rank


def cod_aggregate(rows, level):
    out = {}
    for r in rows:
        if level == "Division":
            key, name, par = r["div"], r["div"], []
        elif level == "Sub Division":
            sub = r["sub"] or f"{r['div']} (no sub division)"
            key, name, par = (r["div"], sub), sub, [r["div"]]
        else:
            key, name, par = r["id"], r["name"], [r["div"], r["sub"]]
        if key in out:
            out[key][2] = [a + b for a, b in zip(out[key][2], r["c"])]
        else:
            out[key] = [name, par, list(r["c"])]
    return out


def cod_rows(dicts, sort, desc):
    """dicts = [period 1] or [period 1, period 2] -> (rows, total).
    row = (name, parents, [[cash, digital, total, % digital] per period], difference or None)."""
    two = len(dicts) == 2
    keys = list(dicts[0]) + ([k for k in dicts[1] if k not in dicts[0]] if two else [])
    pct = lambda c: sd(c[1], c[2]) * 100
    rows = []
    for k in keys:
        src = next(d[k] for d in dicts if k in d)
        blocks = []
        for d in dicts:
            c = d[k][2] if k in d else [0.0, 0.0, 0.0]
            blocks.append(c + [pct(c)])
        diff = blocks[1][3] - blocks[0][3] if two and blocks[0][2] and blocks[1][2] else None
        rows.append((src[0], src[1], blocks, diff))
    key = {"Name (A-Z)": lambda r: r[0].lower(), "COD Cash Count": lambda r: r[2][-1][0],
           "COD Digital Count": lambda r: r[2][-1][1], "Total COD Count": lambda r: r[2][-1][2],
           "% of Digital Transactions": lambda r: r[2][-1][3],
           "Difference": (lambda r: r[3]) if two else (lambda r: r[2][-1][3])}[sort]
    ok = sorted([r for r in rows if key(r) is not None], key=key, reverse=desc)
    rows = ok + [r for r in rows if key(r) is None]       # rows without a difference go last
    tot = []
    for p in range(len(dicts)):
        c = [sum(r[2][p][i] for r in rows) for i in range(3)]
        tot.append(c + [pct(c)])
    diff = tot[1][3] - tot[0][3] if two and tot[0][2] and tot[1][2] else None
    return rows, ("Grand Total", [""] * (len(rows[0][1]) if rows else 0), tot, diff)



def write_cod_sheet(ws, level, labels, rows, total):
    """Standard COD report sheet for Division / Sub Division and comparisons."""
    cod_green = PatternFill("solid", fgColor="A6EC9A")
    cod_yellow = PatternFill("solid", fgColor="FEFAD2")
    cod_red = PatternFill("solid", fgColor="F19E9C")
    header_fill = PatternFill("solid", fgColor="303342")
    npar, two = len(COD_PARENTS[level]), len(labels) == 2
    n0 = 1 + npar
    for j, h in enumerate([level] + COD_PARENTS[level]):
        cell_put(ws, 1, j + 1, h, header_fill, True, color="FFFFFF")
        cell_put(ws, 2, j + 1, None, header_fill)
        ws.merge_cells(start_row=1, start_column=j + 1, end_row=2, end_column=j + 1)
    for p, lab in enumerate(labels):
        c0 = n0 + 1 + 4 * p
        for k, h in enumerate(COD_HEADS):
            cell_put(ws, 1, c0 + k, lab if k == 0 else None, header_fill, True, color="FFFFFF")
            cell_put(ws, 2, c0 + k, h, header_fill, True, color="FFFFFF")
        ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c0 + 3)
    if two:
        cell_put(ws, 1, n0 + 9, "Difference", header_fill, True, color="FFFFFF")
        cell_put(ws, 2, n0 + 9, None, header_fill)
        ws.merge_cells(start_row=1, start_column=n0 + 9, end_row=2, end_column=n0 + 9)
    for k, r in enumerate(rows + [total]):
        is_total, row = k == len(rows), 3 + k
        latest_pct = r[2][-1][3] if r[2] else 0
        fill = YELLOW if is_total else (cod_green if latest_pct >= 70
                                        else cod_yellow if latest_pct >= 50 else cod_red)
        cell_put(ws, row, 1, r[0], fill, is_total)
        for j, parent in enumerate(r[1]):
            cell_put(ws, row, 2 + j, parent, fill, is_total)
        flat = [v for blk in r[2] for v in blk] + ([r[3]] if two else [])
        for j, value in enumerate(flat):
            cell_put(ws, row, n0 + 1 + j, value, fill, is_total,
                     "0.00" if (j % 4 == 3 or j == 8) else "0")
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 30, 48
    ws.column_dimensions["A"].width = 38
    for col in range(2, 2 + npar):
        ws.column_dimensions[L(col)].width = 30
    for col in range(n0 + 1, n0 + 10):
        ws.column_dimensions[L(col)].width = 17
    ws.freeze_panes = ws.cell(3, 2)


def write_cod_office_sheet(ws, division, labels, rows, total):
    """Office-wise layout: one worksheet per division, with the division in the title."""
    # Palette matched to the supplied Excel sample.
    cod_green = PatternFill("solid", fgColor="A6EC9A")
    cod_yellow = PatternFill("solid", fgColor="FEFAD2")
    cod_red = PatternFill("solid", fgColor="F19E9C")
    header_fill = PatternFill("solid", fgColor="303342")
    title_fill = PatternFill("solid", fgColor="F9D949")
    two = len(labels) == 2
    title = f"COD Collection - Office wise {labels[-1]} - {division}"
    ncols = 5 if not two else 10
    cell_put(ws, 1, 1, title, title_fill, True, color="C00000")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    headers = ["Office Name"]
    # The report title already carries the reporting date. Keep column labels concise
    # and avoid repeating that date in every metric heading.
    period_names = ["Period 1", "Period 2"] if two else [""]
    for period_name in period_names:
        prefix = f"{period_name} - " if period_name else ""
        headers += [f"{prefix}Cash Count", f"{prefix}COD Digital Count",
                    f"{prefix}Total COD Count", f"{prefix}Digital Transactions (%)"]
    if two:
        headers += ["Difference (percentage points)"]
    for j, h in enumerate(headers, 1):
        cell_put(ws, 2, j, h, header_fill, True, color="FFFFFF")
    for i, r in enumerate(rows + [total]):
        is_total, excel_row = i == len(rows), i + 3
        latest_pct = r[2][-1][3] if r[2] else 0
        fill = YELLOW if is_total else (cod_green if latest_pct >= 70
                                        else cod_yellow if latest_pct >= 50 else cod_red)
        cell_put(ws, excel_row, 1, "Total" if is_total else r[0], fill, is_total)
        vals = [v for block in r[2] for v in block]
        if two:
            vals.append(r[3] if r[3] is not None else 0)
        for j, value in enumerate(vals, 2):
            cell_put(ws, excel_row, j, value, fill, is_total,
                     "0.00" if ((j - 2) % 4 == 3 or (two and j == ncols)) else "0")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 48
    ws.column_dimensions["A"].width = 38
    for col in range(2, ncols + 1):
        ws.column_dimensions[L(col)].width = 19
    ws.freeze_panes = "B3"


def make_cod_report(p1, p2, levels, sort, desc):
    """One period -> its report; two periods -> period reports and comparison.
    Office level is split into one worksheet per division."""
    wb = Workbook()
    wb.remove(wb.active)
    previews, notes = {}, []
    per = [(k, p) for k, p in ((1, p1), (2, p2)) if p]
    need = {"Division": 0, "Sub Division": 1, "Office": 2}
    # Always include a Division-wise summary, irrespective of selected detail level.
    report_levels = list(dict.fromkeys(["Division"] + list(levels)))
    for level in report_levels:
        if need[level] > min(p[1] for _, p in per):
            notes.append(f"{level}-wise report skipped - it needs "
                         f"{'a Sub Division Level or Office Level' if level == 'Sub Division' else 'an Office Level'} export.")
            continue
        aggs = [(k, p[2], cod_aggregate(p[0], level)) for k, p in per]
        sheets = [(f"Period {k}", [lab], [d]) for k, lab, d in aggs]
        if len(aggs) == 2:
            sheets.append(("Comparison", [aggs[0][1], aggs[1][1]], [aggs[0][2], aggs[1][2]]))

        for prefix, labels, ds in sheets:
            if level != "Office":
                rows, total = cod_rows(ds, sort, desc)
                if level == "Sub Division":
                    # Keep Sub Divisions grouped under their parent Division:
                    # Division A-Z first, then Sub Division A-Z within each Division.
                    rows.sort(key=lambda r: (
                        (r[1][0] if r[1] else "").strip().lower(),
                        r[0].strip().lower()
                    ))
                if level == "Division":
                    short_tag = {"Period 1": "P1", "Period 2": "P2", "Comparison": "CMP"}.get(prefix, "DIV")
                    sheet_name = f"{short_tag}-Division"
                else:
                    sheet_name = f"{prefix} - {LEVEL_SHORT[level]}" if len(report_levels) > 1 else prefix
                ws = wb.create_sheet(sheet_name[:31])
                write_cod_sheet(ws, level, labels, rows, total)
                cols = [level] + COD_PARENTS[level]
                cols += [f"{lab} - {h}" if len(labels) == 2 else h for lab in labels for h in COD_HEADS]
                cols += ["Difference"] if len(labels) == 2 else []
                table = [[r[0]] + r[1] + [v for block in r[2] for v in block] +
                         ([r[3]] if len(labels) == 2 else []) for r in rows + [total]]
                previews[sheet_name] = (f"{level}-wise: {' vs '.join(labels)}",
                                        pd.DataFrame(table, columns=cols))
                continue

            # Group office rows by Division. The division name appears in the sheet title,
            # while each office appears as a row below it (matching the supplied workbook sample).
            division_names = []
            for d in ds:
                for item in d.values():
                    division = item[1][0] if item[1] else ""
                    if division and division not in division_names:
                        division_names.append(division)
            for division in division_names:
                div_dicts = []
                for d in ds:
                    div_dicts.append({
                        key: value for key, value in d.items()
                        if value[1] and value[1][0] == division
                    })
                office_rows, office_total = cod_rows(div_dicts, sort, desc)
                safe_div = re.sub(r"[\[\]:*?/\\\\]", "-", division).strip() or "Division"
                short_div = re.sub(r"\s+Division$", "", safe_div, flags=re.I).strip() or safe_div
                tag = {"Period 1": "OW", "Period 2": "P2", "Comparison": "CMP"}.get(prefix, prefix[:5])
                sheet_name = f"{tag}-{short_div}"[:31]
                # Avoid duplicate names after Excel's 31-character truncation.
                base_name, suffix = sheet_name, 2
                while sheet_name in wb.sheetnames:
                    tail = f"_{suffix}"
                    sheet_name = base_name[:31-len(tail)] + tail
                    suffix += 1
                ws = wb.create_sheet(sheet_name)
                write_cod_office_sheet(ws, division, labels, office_rows, office_total)
                cols = ["Office Name"]
                period_names = ["Period 1", "Period 2"] if len(labels) == 2 else [""]
                cols += [f"{period_name} - {h}" if period_name else h
                         for period_name in period_names for h in COD_HEADS]
                if len(labels) == 2:
                    cols += ["Difference (percentage points)"]
                table = [[r[0]] + [v for block in r[2] for v in block] +
                         ([r[3]] if len(labels) == 2 else []) for r in office_rows + [office_total]]
                previews[sheet_name] = (f"Office-wise: {division} — {' vs '.join(labels)}",
                                        pd.DataFrame(table, columns=cols))
    if not previews:
        raise ValueError(" ".join(notes) or "No COD report could be generated.")
    return to_bytes(wb), previews, notes


def make_cod_directorate_text(rows, report_date, target=95.0):
    """WhatsApp-ready Division-wise digital transaction performance text."""
    div_data = cod_aggregate(rows, "Division")
    values = []
    cash_total = digital_total = cod_total = 0.0
    for division, item in div_data.items():
        cash, digital, total = item[2]
        pct = sd(digital, total) * 100
        values.append((item[0], pct, digital, total))
        cash_total += cash
        digital_total += digital
        cod_total += total
    values.sort(key=lambda x: (-x[1], x[0].lower()))
    overall = sd(digital_total, cod_total) * 100
    below = [name for name, pct, _, _ in values if pct < float(target)]
    lines = [
        f"Please find the status of Digital Transactions Performance Division wise in r/o COD articles delivered on *{report_date}*.",
        "",
        f"Our target is *{float(target):g}%* Digital transactions set by the Directorate.",
        "",
        f"HQR Overall % : {overall:.2f}",
        "",
        "Division wise :",
    ]
    lines.extend(f"{name} : {pct:.2f}" for name, pct, _, _ in values)
    lines += ["", "Other Divisions are requested to follow up." if not below else
              "Divisions requiring follow-up (below Directorate target): " + ", ".join(below) + "."]
    lines += ["", "It is requested to instruct all Delivery officials to accept digital transactions for COD articles delivered, without fail."]
    return "\n".join(lines)


# ---------- 1i) PowerPoint slides from the HQ comparison (add-on: does not change the Excel reports) ----------
PPT_PRODUCT = {"All Products": "All Products", "Speed Letter": "Speed Post Document", "Parcels": "Parcels"}
PPT_TAG = {"All Offices": "All Offices", "BOs": "BOs", "Excluding BOs": "Exc. BOs"}
PPT_LEVELS = {"Sub Division-wise": "Sub Division", "Division-wise": "Division", "Office-wise": "Office"}
PPT_NAME_W = {("delivery", 1): [2.6], ("redrt", 1): [2.6], ("delivery", 2): [2.2, 2.0], ("redrt", 2): [1.75, 1.65],
              ("delivery", 3): [3.0, 1.9, 1.7], ("redrt", 3): [2.7, 1.8, 1.5]}
PPT_YELLOW, PPT_PEACH = "FFFF00", "F7DCC2"
PPT_RED, PPT_GREEN = "FF0000", "13803A"


def indian(n):
    """312920 -> '3,12,920' (Indian digit grouping, as in the reference slides)."""
    s = str(int(round(n)))
    neg, s = s.startswith("-"), s.lstrip("-")
    if len(s) > 3:
        head, tail, parts = s[:-3], s[-3:], []
        while len(head) > 2:
            parts.insert(0, head[-2:])
            head = head[:-2]
        if head:
            parts.insert(0, head)
        s = ",".join(parts + [tail])
    return ("-" if neg else "") + s


def pstr(v):
    d = pct2(v)
    return f"{Decimal('0.00') if d == 0 else d}%"


def bench_val(txt):
    """'85' / '85%' / '' -> '85' (None when empty)."""
    t = str(txt or "").replace("%", "").strip()
    if not t:
        return None
    try:
        return f"{float(t):g}"
    except ValueError:
        raise ValueError(f"Benchmark '{txt}' is not a number")


def hq_ppt_pairs(P, D, one_day=False):
    """Comparisons that can be put on slides -> {label: (earlier products, later products, earlier dates, later dates)}.
    P = {1: .., 2: .., 3: ..} from hq_read_period; D = {k: (from, to)}."""
    txt = (lambda t: range_text(t[0], t[1])) if one_day else (lambda t: f"{t[0]:%d.%m.%Y} to {t[1]:%d.%m.%Y}")
    ptxt = period_text_1 if one_day else period_text
    added = None
    if P.get(2) and P.get(3):
        added = {}
        for sh in P[2]:
            if sh in P[3]:
                x, y = P[2][sh], P[3][sh]
                added[sh] = (x[0], x[1] + y[1], (x[2] + y[2]) if (x[2] and y[2]) else [], min(x[3], y[3]))
    out = {}
    if P.get(1) and added:
        out["Period 1 vs Period 2+3 (added)"] = (P[1], added, txt(D[1]), ptxt(D[2], D[3]))
    for a, b in ((1, 2), (1, 3), (2, 3)):
        if P.get(a) and P.get(b):
            out[f"Period {a} vs Period {b}"] = (P[a], P[b], txt(D[a]), txt(D[b]))
    return out


def ppt_name(n):
    """Names as on the reference slides: 'IP MEDAK NORTH Sub Division' -> 'MEDAK NORTH', 'Medak Division' -> 'Medak'."""
    n = re.sub(r"\s*\(no sub division\)\s*$", "", str(n), flags=re.I)
    n = re.sub(r"\s+(sub\s+)?division\s*$", "", n, flags=re.I)
    return re.sub(r"^(IP|ASP)\s+(?=\S)", "", n.strip())


def _ppt_cell(cell, text, size, bold=False, fill="FFFFFF", color="000000", align=None):
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.oxml.ns import qn
    from lxml import etree
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):                 # thin black borders (before the fill element)
        ln = etree.SubElement(tcPr, qn(tag), w="9525", cap="flat", cmpd="sng", algn="ctr")
        etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr"), val="000000")
        etree.SubElement(ln, qn("a:prstDash"), val="solid")
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor.from_string(fill)
    cell.margin_left = cell.margin_right = Inches(0.04)
    cell.margin_top = cell.margin_bottom = Inches(0.02)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.text_frame.word_wrap = True
    p = cell.text_frame.paragraphs[0]
    p.alignment = align or PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size, run.font.bold, run.font.name = Pt(size), bold, "Calibri"
    run.font.color.rgb = RGBColor.from_string(color)


def _ppt_slide(prs, title, tag, bench, labels, level, nh, rows, total, kind, truncated):
    """One slide: peach title box + scope tag (+ benchmark box), then the yellow-header table of the reference slides.
    rows = data rows of this slide, total = Total row (last slide of a table only) or None."""
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.oxml.ns import qn
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    delivery, npar = kind == "delivery", len(nh)
    parents = list(nh[2:])[::-1]                                          # child -> parent: Office | Sub Division | Division
    nn = 1 + len(parents)
    tag_w, gap, tot_w = (1.85 if tag else 0.0), 0.12, 12.55
    btxt, bsize, bw = "", 12, 0.0
    if bench:
        btxt, bsize = (f"Benchmark: {bench}%", 14) if delivery else (f"Benchmark (Return+Redirection): {bench}%", 12)
        bw = len(btxt) * bsize * 0.0068 + 0.35
    title_w = tot_w - ((tag_w + gap) if tag else 0) - ((bw + gap) if bench else 0)
    tsize = 20
    while tsize > 14 and len(title) * tsize * 0.0063 > title_w - 0.3:
        tsize -= 1
    x, boxes = 0.39, []
    for text, w, size, align in ((title, title_w, tsize, PP_ALIGN.LEFT), (tag, tag_w, 20, PP_ALIGN.CENTER),
                                 (btxt, bw, bsize, PP_ALIGN.CENTER)):
        if text:
            boxes.append((text, x, w, size, align))
            x += w + gap
    for text, bx, w, size, align in boxes:
        box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(bx), Inches(0.28), Inches(w), Inches(0.6))
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string(PPT_PEACH)
        box.line.fill.background()
        box.shadow.inherit = False
        style = box._element.find(qn("p:style"))                       # drop the theme style (no shadow / outline)
        if style is not None:
            box._element.remove(style)
        tf = box.text_frame
        tf.vertical_anchor, tf.word_wrap = MSO_ANCHOR.MIDDLE, True
        tf.margin_left = tf.margin_right = Inches(0.12)
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size, run.font.bold, run.font.name = Pt(size), True, "Calibri"
        run.font.color.rgb = RGBColor.from_string("000000")
    cnt = level != "Office"                                              # count column left out on Office slides (space)
    if delivery:
        block = ["Invoiced", "D+0 Actual Delivery", "D+0 Actual Delivery %"]
    else:
        block = (["Invoiced", "Redirection %", "Return %"] + (["Redirection + Return count"] if cnt else [])
                 + ["Redirection + Return %"])
    ng, n = len(block), len(rows)
    ncols = nn + 2 * ng + 1
    nrows = n + (1 if total else 0)
    shape = slide.shapes.add_table(nrows + 2, ncols, Inches(0.39), Inches(1.1), Inches(tot_w), Inches(5.5))
    tbl = shape.table
    tbl.first_row = tbl.horz_banding = False
    name_w = PPT_NAME_W[(kind, nn)]
    num_w = (tot_w - sum(name_w)) / (ncols - nn)
    for j in range(ncols):
        tbl.columns[j].width = Inches(name_w[j] if j < nn else num_w)
    size = 16 if n <= 6 else 14 if n <= 10 else 12 if n <= 14 else 11
    if level == "Office":
        size = 11 if n <= 10 else 10
    hsize = size if (delivery or size > 12) else size - 1.5
    if level == "Office":
        hsize = min(hsize, 9 if delivery else 8)
    h0, h1 = 0.34, 0.6 if delivery else 0.85
    per = min(0.5, (7.5 - 1.1 - 0.3 - h0 - h1) / max(nrows, 1))
    tbl.rows[0].height, tbl.rows[1].height = Inches(h0), Inches(h1)
    for r in range(2, nrows + 2):
        tbl.rows[r].height = Inches(per)
    first = ["Office" if level == "Office" else "Sub Division" if level == "Sub Division" else "Division"] + parents
    heads = first + block + block + ["Difference"]
    dates = [""] * nn + [labels[0]] + [""] * (ng - 1) + [labels[1]] + [""] * (ng - 1) + [""]
    for j in range(ncols):
        _ppt_cell(tbl.cell(0, j), dates[j], size + 1, True, PPT_YELLOW)
        _ppt_cell(tbl.cell(1, j), heads[j], hsize, True, PPT_YELLOW)
    for c0 in (nn, nn + ng):
        tbl.cell(0, c0).merge(tbl.cell(0, c0 + ng - 1))
    good = -1 if kind == "redrt" else 1                                  # which direction of change is good
    for i, r in enumerate(rows + ([total] if total else [])):
        last = bool(total) and i == len(rows)
        m1, m2, ch = r[npar:npar + 12], r[npar + 12:npar + 24], r[npar + 24:npar + 36]
        if delivery:
            cells = lambda m: [indian(m[1]), indian(m[3]), pstr(m[4])]
            diff = ch[4]
        else:
            cells = lambda m: ([indian(m[1]), pstr(m[6]), pstr(m[8])] + ([indian(m[10])] if cnt else []) + [pstr(m[11])])
            diff = ch[11]
        vals = cells(m1) + cells(m2)
        if last:
            lead = ["Total (all rows)" if truncated else ""] + [""] * (nn - 1)
        else:
            lead = [ppt_name(x) for x in [r[1]] + list(r[2:npar])[::-1]]
        fill = PPT_YELLOW if last else "FFFFFF"
        for j, v in enumerate(lead + vals):
            _ppt_cell(tbl.cell(2 + i, j), v, size, last, fill, align=PP_ALIGN.LEFT if (j < nn and not last) else None)
        color = "000000" if abs(diff) < 0.00005 else (PPT_GREEN if diff * good > 0 else PPT_RED)
        _ppt_cell(tbl.cell(2 + i, ncols - 1), pstr(diff), size, last, fill, color)
    return slide


def make_hq_ppt(early, later, ranges, level, wording, bench=(None, None), rows_per=18, max_rows=0,
                worst_first=False, max_slides=700):
    """early / later = {sheet: (report name, [All rows], [BO rows], rank)}; ranges = date text of the two periods;
    bench = (delivery benchmark, return+redirection benchmark) as text or None.
    -> (pptx bytes, notes, number of slides). All Delivery slides first, then all Return & Redirection slides; for each
    product: All Offices, BOs, Exc. BOs (the last two only when both periods have a BOs file). Long tables continue on
    the next slide (rows_per rows per slide); max_rows > 0 keeps only the first rows of each table."""
    from pptx import Presentation
    from pptx.util import Inches
    need = {"Division": 0, "Sub Division": 1, "Office": 2}[level]
    notes, plan = [], []
    for kind, what, sort, desc, bm in (("delivery", "Actual Delivery", 4, not worst_first, bench[0]),
                                       ("redrt", "Return & Redirection", 11, worst_first, bench[1])):
        for sh in PPT_PRODUCT:
            if sh not in early or sh not in later:
                if kind == "delivery" and (sh in early or sh in later):
                    notes.append(f"{PPT_PRODUCT[sh]}: files are needed for both periods - no slides.")
                continue
            x, y = early[sh], later[sh]
            if need > min(x[3], y[3]):
                if kind == "delivery":
                    notes.append(f"{PPT_PRODUCT[sh]}: {level}-wise slides need "
                                 f"{'an Office Level' if level == 'Office' else 'a Sub Division Level or Office Level'} export.")
                continue
            if bool(x[2]) != bool(y[2]) and kind == "delivery":
                notes.append(f"{PPT_PRODUCT[sh]}: BOs file given for one period only - only the All Offices slides.")
            s1, s2 = dict(hq_scopes(x[1], x[2], level)), dict(hq_scopes(y[1], y[2], level))
            for sc in [k for k in s1 if k in s2]:
                nh, table = trio_table(level, s1[sc], s2[sc], False, sort, desc, 1)       # % on Invoiced, sorted
                data, total = table[:-1], table[-1]
                if not data:
                    continue
                cut = bool(max_rows) and len(data) > max_rows
                data = data[:max_rows] if cut else data
                pages = [data[i:i + rows_per] for i in range(0, len(data), rows_per)]
                plan.append((f"D+0 {PPT_PRODUCT[sh]} \u2013 {what} -{wording}", PPT_TAG[sc], bm, nh, pages, total, kind, cut))
    total_slides = sum(len(p[4]) for p in plan)
    if not total_slides:
        raise ValueError(" ".join(notes) or "No slides could be made.")
    if total_slides > max_slides:
        raise ValueError(f"That would be {total_slides} slides (limit {max_slides}). Use Sub Division-wise, or set "
                         "'Max rows per table', or a larger 'Rows per slide'.")
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for title, tag, bm, nh, pages, total, kind, cut in plan:
        for i, rows in enumerate(pages):
            t = title + (f" ({i + 1}/{len(pages)})" if len(pages) > 1 else "")
            _ppt_slide(prs, t, tag, bm, ranges, level, nh, rows, total if i == len(pages) - 1 else None, kind, cut)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue(), notes, total_slides


# ---------- 1j) 24/48 Reports (DDD Letter / DDD Parcel product types) ----------
DD_PRODUCTS = [("24SPD", "24 SPD", "24 Speed Post Document", "DDD Letter"),
               ("48SPD", "48 SPD", "48 Speed Post Document", "DDD Letter"),
               ("24SPP", "24 SPP", "24 Speed Post Parcel", "DDD Parcel"),
               ("24SPPS", "24 SPP Special", "24 Speed Post Parcel Special", "DDD Parcel"),
               ("48SPP", "48 SPP", "48 Speed Post Parcel", "DDD Parcel")]
DD_LEVELS = {"Division Level": "Division", "Sub Division Level": "Sub Division", "Office Level": "Office"}
OFFICE_TYPES = ["All Offices", "General Post Office", "Head Post Office", "Sub Post Office", "Branch Post Office",
                "Integrated Delivery Centre", "Nodal Delivery Centre"]
TINT1, TINT2 = "EDF1E2", "DEEAF6"
DD_GREEN, DD_RED = "2EA44F", "E5322D"


def infer_office_type(name, ot=""):
    """Office type of a row: from the file's own 'Office Type' when it names a type, else from the office name."""
    t = str(ot or "").strip().lower()
    for key, label in (("general post", OFFICE_TYPES[1]), ("head post", OFFICE_TYPES[2]), ("sub post", OFFICE_TYPES[3]),
                       ("branch post", OFFICE_TYPES[4]), ("integrated delivery", OFFICE_TYPES[5]),
                       ("nodal delivery", OFFICE_TYPES[6])):
        if key in t:
            return label
    code = {"gpo": OFFICE_TYPES[1], "hpo": OFFICE_TYPES[2], "spo": OFFICE_TYPES[3], "bpo": OFFICE_TYPES[4],
            "idc": OFFICE_TYPES[5], "dc": OFFICE_TYPES[5], "ndc": OFFICE_TYPES[6]}.get(t)
    if code:
        return code
    n = str(name)
    for rx, label in ((r"\bNDC\b", OFFICE_TYPES[6]), (r"\b(?:I?DC)\b", OFFICE_TYPES[5]), (r"\bG\.?P\.?O\b", OFFICE_TYPES[1]),
                      (r"\bH\.?O\b", OFFICE_TYPES[2]), (r"\bB\.?O\b", OFFICE_TYPES[4]), (r"\bS\.?O\b", OFFICE_TYPES[3])):
        if re.search(rx, n, re.I):
            return label
    return ""


def dd_read_period(st, f, tag, types):
    """Uploaded files of one period -> {short name: (full name, [rows], [], level rank)} (one entry per product type)."""
    out = {}
    for key, short, full, cat in DD_PRODUCTS:
        fl = f.get(key)
        if not fl:
            continue
        rows, rank = read_hq(fl)
        mine = [r for r in rows if full.lower() in [x.lower() for x in r["pt"]]]       # file holds several products
        rows = mine or rows
        if types and rank == 2:
            rows = [r for r in rows if infer_office_type(r["name"], r["ot"]) in types]
            if not rows:
                st.warning(f"{tag} - {full}: no offices of the selected office type in the file - skipped.")
                continue
        elif types:
            st.warning(f"{tag} - {full}: the office type filter needs an Office Level export - not applied.")
        out[short] = (full, [rows], [], rank)
    return out


def make_2448_workbook(P, D, levels, bases, sort=4, desc=True, on=1):
    """P = {1: .., 2: ..} from dd_read_period. Sheets: every period's D+0 report (per product type), then the
    Period 1 vs Period 2 comparison (when both periods are given)."""
    wb = Workbook()
    wb.remove(wb.active)
    previews, notes = {}, []
    txt = lambda t: f"{t[0]:%d.%m.%Y} to {t[1]:%d.%m.%Y}"
    have = [k for k in (1, 2) if P.get(k)]

    def keep(res):
        previews.update(res[0])
        notes.extend(n for n in res[1] if n not in notes)

    for k in have:
        jobs = [(sh, v[0], v[1], v[2], v[3]) for sh, v in P[k].items()]
        keep(add_hq_report_sheets(wb, jobs, levels, bases, txt(D[k]), sort, desc, f"P{k} " if len(have) > 1 else ""))
    if len(have) == 2:
        cj = []
        for key, short, full, cat in DD_PRODUCTS:
            if short in P[1] and short in P[2]:
                x, y = P[1][short], P[2][short]
                cj.append((short, x[0], x[1], x[2], y[1], y[2], min(x[3], y[3])))
            elif short in P[1] or short in P[2]:
                notes.append(f"{full}: files are needed for both periods - not in the comparison.")
        keep(add_hq_comparison_sheets(wb, cj, levels, bases, ("Period 1", "Period 2"), (txt(D[1]), txt(D[2])),
                                      sort, desc, on, "P1vP2 "))
    if not previews:
        raise ValueError(" ".join(notes) or "Nothing to make.")
    return to_bytes(wb), previews, notes


def _dd_slide(prs, title, prod, bench, labels, level, npar, rows, total, total_label, recv, logo):
    """One slide in the 24/48 layout: peach title, benchmark box, logo, yellow header with tinted period blocks."""
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.oxml.ns import qn
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    nn, x0, tw = npar - 1, 0.7, 11.9                                   # Division 1 | Sub Division 2 | Office 3 name columns

    def peach(text, x, w, size, align):
        box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(0.5), Inches(w), Inches(0.6))
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string(PPT_PEACH)
        box.line.fill.background()
        box.shadow.inherit = False
        style = box._element.find(qn("p:style"))
        if style is not None:
            box._element.remove(style)
        tf = box.text_frame
        tf.vertical_anchor, tf.word_wrap = MSO_ANCHOR.MIDDLE, True
        tf.margin_left = tf.margin_right = Inches(0.1)
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size, run.font.bold, run.font.name = Pt(size), True, "Calibri"
        run.font.color.rgb = RGBColor.from_string("000000")

    right = x0 + tw - (1.1 if logo else 0)
    bw = 0.0
    if bench:
        btxt = f"Benchmark: {bench}%"
        bw = len(btxt) * 20 * 0.0068 + 0.4
        peach(btxt, right - bw, bw, 20, PP_ALIGN.CENTER)
    max_w = right - bw - (0.2 if bench else 0) - x0
    tsize = 26
    while tsize > 14 and len(title) * tsize * 0.0066 + 0.3 > max_w:
        tsize -= 1
    peach(title, x0, min(max_w, len(title) * tsize * 0.0066 + 0.3), tsize, PP_ALIGN.LEFT)
    if logo:
        slide.shapes.add_picture(io.BytesIO(logo), Inches(x0 + tw - 0.95), Inches(0.12), height=Inches(1.0))
    n = len(rows)
    nrows = n + (1 if total else 0)
    ncols = nn + 7
    shape = slide.shapes.add_table(nrows + 2, ncols, Inches(x0), Inches(1.4), Inches(tw), Inches(5.0))
    tbl = shape.table
    tbl.first_row = tbl.horz_banding = False
    namew = {1: [3.4], 2: [2.0, 2.3], 3: [1.7, 1.9, 2.6]}[nn]
    comp_w = 1.4 if nn < 3 else 1.1
    num_w = (tw - sum(namew) - comp_w) / 6
    for j, w in enumerate(namew + [num_w] * 6 + [comp_w]):
        tbl.columns[j].width = Inches(w)
    size = 16 if n <= 8 else 14 if n <= 12 else 12 if n <= 16 else 11
    if level == "Office":
        size = 11 if n <= 10 else 10
    h0, h1 = 0.5, 0.62
    per = min(0.55, (7.5 - 1.4 - 0.3 - h0 - h1) / max(nrows, 1))
    tbl.rows[0].height, tbl.rows[1].height = Inches(h0), Inches(h1)
    for r in range(2, nrows + 2):
        tbl.rows[r].height = Inches(per)
    cnt_lab = "Received" if recv else "Invoiced"
    top = [prod] + [""] * (nn - 1) + [labels[0], "", "", labels[1], "", "", ""]
    heads = ["Division Name", "Sub Division Name", "Office Name"][:nn] + [cnt_lab, "Delivered", "%"] * 2 + ["Comparison"]
    for j in range(ncols):
        fill = PPT_YELLOW if (j < nn or j == ncols - 1) else (TINT1 if j < nn + 3 else TINT2)
        _ppt_cell(tbl.cell(0, j), top[j], size + 1, True, PPT_YELLOW if j < nn or j >= nn + 6 else fill)
        _ppt_cell(tbl.cell(1, j), heads[j], size, True, fill)
    for c0, c1 in ((0, nn - 1), (nn, nn + 2), (nn + 3, nn + 5)):
        if c1 > c0:
            tbl.cell(0, c0).merge(tbl.cell(0, c1))
    for i, r in enumerate(rows + ([total] if total else [])):
        last = bool(total) and i == n
        m1, m2, ch = r[npar:npar + 12], r[npar + 12:npar + 24], r[npar + 24:npar + 36]
        cells = lambda m: [str(int(round(m[0 if recv else 1]))), str(int(round(m[3]))), pstr(m[4])]
        lead = ([total_label] + [""] * (nn - 1)) if last else [ppt_name(x) for x in list(r[2:npar]) + [r[1]]]
        for j, v in enumerate(lead):
            _ppt_cell(tbl.cell(2 + i, j), v, size, last, PPT_YELLOW if last else "FFFFFF")
        for j, v in enumerate(cells(m1) + cells(m2)):
            _ppt_cell(tbl.cell(2 + i, nn + j), v, size, last, TINT1 if j < 3 else TINT2)
        d = ch[4]
        color = "000000" if abs(d) < 0.00005 else (DD_GREEN if d > 0 else DD_RED)
        _ppt_cell(tbl.cell(2 + i, ncols - 1), pstr(d), size, last, PPT_YELLOW if last else "FFFFFF", color)
        if last and nn > 1:
            tbl.cell(2 + i, 0).merge(tbl.cell(2 + i, nn - 1))
    return slide


def make_2448_ppt(P1, P2, ranges, level, wording, bench="", total_label="Total HQR", recv=True, rows_per=15,
                  max_rows=0, worst_first=False, logo=None, max_slides=700):
    """One slide (or several for long tables) per product type: Period 1 vs Period 2, % = Delivered / Received (or
    Invoiced), rows from best to worst Delivery % of Period 2. -> (pptx bytes, notes, number of slides)."""
    from pptx import Presentation
    from pptx.util import Inches
    need = {"Division": 0, "Sub Division": 1, "Office": 2}[level]
    notes, plan = [], []
    for key, short, full, cat in DD_PRODUCTS:
        if short not in P1 or short not in P2:
            if short in P1 or short in P2:
                notes.append(f"{full}: files are needed for both periods - no slides.")
            continue
        x, y = P1[short], P2[short]
        if need > min(x[3], y[3]):
            notes.append(f"{full}: {level}-wise slides need " + ("an Office Level" if level == "Office"
                                                               else "a Sub Division Level or Office Level") + " export.")
            continue
        d1, d2 = hq_scopes(x[1], [], level)[0][1], hq_scopes(y[1], [], level)[0][1]
        nh, table = trio_table(level, d1, d2, recv, 4, not worst_first, 1)
        data, total = table[:-1], table[-1]
        if not data:
            continue
        cut = bool(max_rows) and len(data) > max_rows
        data = data[:max_rows] if cut else data
        plan.append((full, len(nh), [data[i:i + rows_per] for i in range(0, len(data), rows_per)], total, cut))
    n_slides = sum(len(p[2]) for p in plan)
    if not n_slides:
        raise ValueError(" ".join(notes) or "No slides could be made.")
    if n_slides > max_slides:
        raise ValueError(f"That would be {n_slides} slides (limit {max_slides}). Use Sub Division-wise, or set "
                         "'Max rows per table', or a larger 'Rows per slide'.")
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for full, npar, pages, total, cut in plan:
        for i, rows in enumerate(pages):
            t = f"{full} {wording}" + (f" ({i + 1}/{len(pages)})" if len(pages) > 1 else "")
            _dd_slide(prs, t, full, bench, ranges, level, npar, rows, total if i == len(pages) - 1 else None,
                      total_label + (" (all rows)" if cut else ""), recv, logo)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue(), notes, n_slides


# ---------- 1k) Region wise D+0 reports: the HQ D+0 engine (Period 1 / 2 / 3) with the Region as the unit ----------
def read_region(f):
    """Region level raw file -> (rows in the same shape as read_hq, level rank 0). The Region is kept as the
    'Division' column, so the sheets read 'Name of the Division' exactly like the sample report."""
    d = read_raw(f)
    return [{"id": n, "div": n, "sub": "", "name": n, "c": c, "ot": "", "pt": []} for n, c in d.items()], 0


def region_read_period(st, f, tag):
    """Uploaded files of one period -> {sheet: (report name, [All rows], [BO rows], 0)} (same shape as hq_read_period)."""
    out = {}
    for sheet, rname, ak, bk, need in HQ_GROUPS:
        alls, bos = [f[k] for k in ak if f[k]], [f[k] for k in bk if f[k]]
        if not alls:
            continue
        if len(alls) < need or (bos and len(bos) < need):
            st.warning(f"{tag} - {rname}: only some of the files were uploaded, so the figures are incomplete.")
        out[sheet] = (rname, [read_region(x)[0] for x in alls], [read_region(x)[0] for x in bos], 0)
    return out


# ---------- 1m) NDC / DC D+0 reports: Brief + Detailed Excel, comparison slides and texts from the raw files ----------
ND_PRODUCTS = ["NDCs", "DCs", "NDC DC", "24 NDCs", "24 DCs", "24 NDC DC"]
ND_CORE = {"NDCs": "Delivery Transit Analysis NDCs", "DCs": "Delivery Transit Analysis DCs",
           "NDC DC": "Delivery Transit Analysis NDC DC (All Products)",
           "24 NDCs": "NDC (24 SP)- Delivery Transit Analysis", "24 DCs": "DCs (24 SP)- Delivery Transit Analysis",
           "24 NDC DC": "NDCs/DCs (24 SP)- Delivery Transit Analysis"}
ND_SLIDE = {"DCs": "IDC", "NDCs": "NDC", "24 DCs": "24 IDC", "24 NDCs": "24 NDC", "24 NDC DC": "24 NDC & IDC"}
ND_SLIDE_ORDER = ["DCs", "NDCs", "24 DCs", "24 NDCs", "24 NDC DC"]
ND_FILES = [("ndc_all", "NDCs - All Products file"), ("dc_all", "DCs - All Products file"),
            ("ndc_24", "NDCs - 24 Speed Post file"), ("dc_24", "DCs - 24 Speed Post file")]
ND_BENCH = {"DCs": ("85", "12"), "NDCs": ("90", "5"), "24 DCs": ("", ""), "24 NDCs": ("", ""), "24 NDC DC": ("", "")}
ND_SORTS = ["Delivery % (best first)", "Return % (lowest first)", "Redirection % (lowest first)",
            "Return + Redirection % (lowest first)", "Office Name (A to Z)"]
ND_SORT_DEFAULTS = {"NDCs": ND_SORTS[3], "DCs": ND_SORTS[3], "NDC DC": ND_SORTS[3], "24": ND_SORTS[0]}
ND_TEXT_DEFAULTS = {"ndc": (95.0, 85.0, 5.0, 5.0), "dc": (95.0, 85.0, 5.0, 15.0), "24": (85.0, 85.0, 5.0, 10.0)}
# metric = (heading, function of counts c = [received, invoiced, delivered, redirected, returned], format, good direction)
ND_BRIEF = [("Invoiced", lambda c: c[1], "#,##0", 0),
            ("D+0 Delivered", lambda c: c[2], "#,##0", 0),
            ("D+0 Delivered %", lambda c: sd(c[2], c[1]), "0.00%", 1),
            ("D+0 Redirected", lambda c: c[3], "#,##0", 0),
            ("D+0 Redirected %", lambda c: sd(c[3], c[1]), "0.00%", -1),
            ("D+0 Returned", lambda c: c[4], "#,##0", 0),
            ("D+0 Returned %", lambda c: sd(c[4], c[1]), "0.00%", -1),
            ("Redirection +Return", lambda c: c[3] + c[4], "#,##0", 0),
            ("Redirection +Return %", lambda c: sd(c[3] + c[4], c[1]), "0.00%", -1)]
ND_DETAILED = [("Received", lambda c: c[0], "#,##0", 0),
               ("Invoiced", lambda c: c[1], "#,##0", 0),
               ("Invoiced %", lambda c: sd(c[1], c[0]), "0.00%", 1),
               ("D+0 Delivered", lambda c: c[2], "#,##0", 0),
               ("D+0 Delivered %", lambda c: sd(c[2], c[1]), "0.00%", 1),
               ("D+0 Redirected", lambda c: c[3], "#,##0", 0),
               ("D+0 Redirected %", lambda c: sd(c[3], c[1]), "0.00%", -1),
               ("D+0 Returned", lambda c: c[4], "#,##0", 0),
               ("D+0 Returned %", lambda c: sd(c[4], c[1]), "0.00%", -1),
               ("D+0 (Delivered+Returned+Redirected)", lambda c: c[2] + c[3] + c[4], "#,##0", 0),
               ("D+0 (Delivered+Returned+Redirected) (Received) %", lambda c: sd(c[2] + c[3] + c[4], c[0]), "0.00%", 1),
               ("D+0 (Delivered+Returned+Redirected) (Invoiced) %", lambda c: sd(c[2] + c[3] + c[4], c[1]), "0.00%", 1),
               ("Redirection +Return", lambda c: c[3] + c[4], "#,##0", 0),
               ("Redirection +Return %", lambda c: sd(c[3] + c[4], c[1]), "0.00%", -1)]
ND_NAMES = ["S.No.", "Division", "Sub Division", "Name of the Office"]
_ND_NDC, _ND_DC, _ND_MIX = (PatternFill("solid", fgColor=c) for c in ("FCE4D6", "DCE6F1", "E2EFDA"))
ND_COLORS = {"NDCs": (None, _ND_NDC, _ND_NDC), "24 NDCs": (None, _ND_NDC, _ND_NDC),
             "DCs": (None, _ND_DC, _ND_DC), "24 DCs": (None, _ND_DC, _ND_DC),
             "NDC DC": (None, _ND_MIX, _ND_MIX), "24 NDC DC": (None, _ND_MIX, _ND_MIX)}


# Default manpower strength supplied in the Manpower workbook (14.12.2026).
# Edit the three strength columns in the sidebar; handling capacity is recalculated automatically.
ND_DEFAULT_DC_STRENGTH = [
    ["DC Patancheru", 1, 14, 23], ["Musheerabad IDC", 1, 53, 3],
    ["Humayunnagar DC", 0, 25, 3], ["Sanathnagar IE DC", 1, 40, 9],
    ["Vanasthalipuram IDC", 1, 22, 24], ["IDC Charminar", 1, 49, 4],
    ["IDC HAL", 1, 27, 13], ["SECUNDERABAD IDC", 1, 55, 3],
    ["Hyderabad GPO IDC", 1, 64, 2], ["Banjara Hills DC", 1, 35, 12],
    ["IDC Kukatpally", 3, 61, 18], ["DC Shamirpet", 0, 5, 5],
    ["IDC IDA Jeedimetla", 1, 14, 21], ["Kothaguda DC", 2, 27, 8],
    ["Lingampally DC", 3, 31, 17], ["IDC Kandlakoya", 0, 3, 13],
    ["Shamshabad DC", 0, 1, 11], ["Mankhal DC", 0, 0, 9], ["DC Uppal", 1, 22, 22],
]
ND_DEFAULT_NDC_STRENGTH = [
    ["NDC Ibrahim Bagh Lines", 1, 3, 4], ["NDC Trimulgherry", 1, 9, 0],
    ["NDC Barkatpura", 1, 6, 1], ["NDC Kanchanbagh", 1, 5, 3],
    ["NDC Rajendranagar", 1, 4, 3], ["NDC ECIL", 1, 5, 3],
    ["NDC Chitrapuri Colony", 1, 7, 2],
]
ND_STRENGTH_COLUMNS = ["Office Name", "4-Wheeler Beats Postman", "2-Wheeler Beats Postman", "GDS"]
ND_CAPACITY_RATES = {"DC": (70, 90, 60), "NDC": (70, 55, 35)}

def nd_capacity_key(name):
    return " ".join(re.sub(r"[^a-z0-9 ]", "", str(name).lower()).split())

def nd_capacity_tables(dc_df, ndc_df):
    """Return office -> handling capacity map and the calculated DC/NDC display tables."""
    import pandas as pd
    tables, mapping = {}, {}
    for kind, df in (("DC", dc_df), ("NDC", ndc_df)):
        clean = df.copy()
        clean = clean.dropna(subset=["Office Name"])
        for c in ND_STRENGTH_COLUMNS[1:]:
            clean[c] = pd.to_numeric(clean[c], errors="coerce").fillna(0).clip(lower=0)
        clean["Office Name"] = clean["Office Name"].astype(str).str.strip()
        a, b, g = ND_CAPACITY_RATES[kind]
        clean["Total Manpower"] = clean[ND_STRENGTH_COLUMNS[1:]].sum(axis=1)
        clean["Handling Capacity"] = (clean[ND_STRENGTH_COLUMNS[1]] * a +
                                       clean[ND_STRENGTH_COLUMNS[2]] * b +
                                       clean[ND_STRENGTH_COLUMNS[3]] * g).round().astype(int)
        for _, row in clean.iterrows():
            if row["Office Name"]:
                mapping[nd_capacity_key(row["Office Name"])] = int(row["Handling Capacity"])
        tables[kind] = clean
    return mapping, tables

def nd_handling_capacity_workbook(tables):
    """Standalone workbook with DC and NDC manpower inputs and calculated handling capacity."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Handling Capacity"
    heads = ["Office Name", "4-Wheeler Beats Postman", "2-Wheeler Beats Postman", "GDS",
             "Total Manpower", "Handling Capacity"]
    r0 = 1
    colors_dc = (None, _ND_DC, _ND_DC)
    colors_ndc = (None, _ND_NDC, _ND_NDC)
    for kind, label, colors in (("DC", "DC Handling Capacity", colors_dc),
                                ("NDC", "NDC Handling Capacity", colors_ndc)):
        df = tables[kind]
        rows = [[str(x["Office Name"]), int(x[ND_STRENGTH_COLUMNS[1]]), int(x[ND_STRENGTH_COLUMNS[2]]),
                 int(x[ND_STRENGTH_COLUMNS[3]]), int(x["Total Manpower"]), int(x["Handling Capacity"])]
                for _, x in df.iterrows()]
        totals = [sum(row[j] for row in rows) for j in range(1, 6)]
        rows.append(["Total"] + totals)
        write_block(ws, 1, label, heads, rows, [None, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0"],
                    r0, colors)
        r0 += len(rows) + 3
    for col, width in enumerate([34, 20, 20, 12, 16, 20], 1):
        ws.column_dimensions[L(col)].width = width
    ws.freeze_panes = "B3"
    return to_bytes(wb)


def nd_read_period(st, f, tag):
    """Raw files of one period -> {product: {key: [office, [division, sub division], counts]}} (sheet order).
    The 24 files have one row per product, so rows of the same office are added up. '24 NDC DC' = DCs then NDCs."""
    aggs = {}
    for slot, prod, kind in (("ndc_all", "NDCs", "NDC"), ("dc_all", "DCs", "DC"),
                             ("ndc_24", "24 NDCs", "NDC"), ("dc_24", "24 DCs", "DC")):
        fl = f.get(slot)
        if not fl:
            continue
        rows, rank = read_hq(fl)
        if rank < 2:
            raise ValueError(f"{fl.name}: this is not an office level file (it has no office rows).")
        types = {r["ot"].upper() for r in rows if r["ot"]}
        if kind == "NDC" and types and "NDC" not in types:
            st.warning(f"{tag}: {fl.name} does not look like an NDC file (Office Type: {', '.join(sorted(types))}).")
        if kind == "DC" and "NDC" in types:
            st.warning(f"{tag}: {fl.name} looks like an NDC file - did you put it in a DCs box?")
        aggs[prod] = hq_aggregate(rows, "Office")
    out = {p: aggs[p] for p in ("NDCs", "DCs", "24 NDCs", "24 DCs") if p in aggs}
    if "NDCs" in aggs and "DCs" in aggs:
        out["NDC DC"] = hq_add([aggs["DCs"], aggs["NDCs"]])
    elif "NDCs" in aggs or "DCs" in aggs:
        st.warning(f"{tag}: the 'NDC DC' consolidated sheet needs both All Products files (NDCs and DCs) - skipped.")
    if "24 NDCs" in aggs and "24 DCs" in aggs:
        out["24 NDC DC"] = hq_add([aggs["24 DCs"], aggs["24 NDCs"]])
    elif "24 NDCs" in aggs or "24 DCs" in aggs:
        st.warning(f"{tag}: the '24 NDC DC' sheet needs both 24 files (NDCs and DCs) - skipped.")
    return out


def nd_items(d1, d2=None, sort=ND_SORTS[0]):
    """Rows of one sheet -> [(office, sub division, division, counts period 1, counts period 2 or None)]."""
    keys = list(d1) if d2 is None else list(d2) + [k for k in d1 if k not in d2]
    zero, items = [0.0] * 5, []
    for k in keys:
        a, b = d1.get(k), (d2.get(k) if d2 is not None else None)
        src = b or a
        c1 = a[2] if a else zero
        c2 = None if d2 is None else (b[2] if b else zero)
        if not any(c1) and not (c2 and any(c2)):
            continue
        par = src[1]                                                   # [division, sub division]
        items.append((src[0], par[1] if len(par) > 1 else "", par[0] if par else "", c1, c2))
    last = lambda t: t[4] if t[4] is not None else t[3]
    if sort == ND_SORTS[0]:
        items.sort(key=lambda t: sd(last(t)[2], last(t)[1]), reverse=True)
    elif sort == ND_SORTS[1]:
        items.sort(key=lambda t: sd(last(t)[4], last(t)[1]))
    elif sort == ND_SORTS[2]:
        items.sort(key=lambda t: sd(last(t)[3], last(t)[1]))
    elif sort == ND_SORTS[3]:
        items.sort(key=lambda t: sd(last(t)[3] + last(t)[4], last(t)[1]))
    elif sort == ND_SORTS[4]:
        items.sort(key=lambda t: str(t[0]).strip().casefold())
    return items


def _nd_widths(ws, ncols, cmp_):
    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 27
    ws.column_dimensions["C"].width = 32
    ws.column_dimensions["D"].width = 30
    ws.column_dimensions["E"].width = 18  # Handling Capacity
    for col in range(6, ncols + 1):
        ws.column_dimensions[L(col)].width = 14
    ws.freeze_panes = "A4" if cmp_ else "A3"


def nd_single_sheet(ws, title, items, metrics, prod, capacity_map=None):
    capacity_map = capacity_map or {}
    name_heads = ND_NAMES + ["Handling Capacity"]
    heads = name_heads + [m[0] for m in metrics]
    table = [[i + 1, div, sub, n, capacity_map.get(nd_capacity_key(n), 0)] +
             [m[1](c) for m in metrics] for i, (n, sub, div, c, _) in enumerate(items)]
    tot = [sum(it[3][k] for it in items) for k in range(5)]
    total_capacity = sum(capacity_map.get(nd_capacity_key(it[0]), 0) for it in items)
    table.append(["", "", "", "Total", total_capacity] + [m[1](tot) for m in metrics])
    fmts = [None] * 5 + [m[2] for m in metrics]
    write_block(ws, 1, title, heads, table, fmts, 1, ND_COLORS[prod])
    _nd_widths(ws, len(heads), False)
    return heads, table, fmts


def nd_cmp_sheet(ws, title, tops, items, metrics, prod, capacity_map=None):
    capacity_map = capacity_map or {}
    heads = [m[0] for m in metrics]
    fm = [m[2] for m in metrics]
    t1 = [sum(it[3][k] for it in items) for k in range(5)]
    t2 = [sum(it[4][k] for it in items) for k in range(5)]
    total_capacity = sum(capacity_map.get(nd_capacity_key(it[0]), 0) for it in items)
    table = []
    for i, (n, sub, div, c1, c2) in enumerate(items + [("Total", "", "", t1, t2)]):
        v1, v2 = [m[1](c1) for m in metrics], [m[1](c2) for m in metrics]
        cap = total_capacity if n == "Total" else capacity_map.get(nd_capacity_key(n), 0)
        table.append(["" if n == "Total" else i + 1, div, sub, n, cap] + v1 + v2 + [round(y - x, 4) for x, y in zip(v1, v2)])
    fmts = fm + fm + [CHG[f] for f in fm]
    name_heads = ND_NAMES + ["Handling Capacity"]
    write_trio(ws, 1, title, name_heads, heads, table, tops, fmts, [m[3] for m in metrics], ND_COLORS[prod])
    _nd_widths(ws, 5 + 3 * len(heads), True)
    return heads, table, [None] * 5 + fmts


def nd_workbook(A, D, detailed, sort=ND_SORTS[0], capacity_map=None):
    """A = {1: .., 2: .., 3: ..} (nd_read_period results); D = {k: (from, to)}.
    Sheet groups like the HQ reports: every period, Period 2 vs 3, Period 2 + 3, Period 1 vs (2 + 3 | 2 | 3).
    One period only -> plain sheet names exactly as in the sample workbooks."""
    metrics = ND_DETAILED if detailed else ND_BRIEF
    capacity_map = capacity_map or {}
    wb = Workbook()
    wb.remove(wb.active)
    previews, notes = {}, []
    txt = lambda t: range_text(t[0], t[1])
    have = [k for k in (1, 2, 3) if A.get(k)]
    sort_map = sort if isinstance(sort, dict) else {}
    def sort_for(prod):
        if prod in ("NDCs", "DCs", "NDC DC"):
            return sort_map.get(prod, ND_SORT_DEFAULTS[prod])
        return sort_map.get("24", ND_SORT_DEFAULTS["24"])

    def add_single(pd_, rng, prefix):
        for prod in ND_PRODUCTS:
            if prod in pd_:
                ws = wb.create_sheet(f"{prefix}{prod}")
                title = f"{ND_CORE[prod]} -{rng}"
                heads, table, fm = nd_single_sheet(ws, title, nd_items(pd_[prod], None, sort_for(prod)), metrics, prod, capacity_map)
                previews[ws.title] = (title, pd.DataFrame(table, columns=heads), fm)

    def add_cmp(early, late, labels, rngs, prefix):
        for prod in ND_PRODUCTS:
            if prod in early and prod in late:
                ws = wb.create_sheet(f"{prefix}{prod}")
                title = f"{ND_CORE[prod]} -{labels[0]} {rngs[0]} vs {labels[1]} {rngs[1]}"
                tops = (f"{labels[0]} : {rngs[0]}", f"{labels[1]} : {rngs[1]}", f"{labels[0]} Vs {labels[1]}")
                heads, table, fm = nd_cmp_sheet(ws, title, tops,
                                                nd_items(early[prod], late[prod], sort_for(prod)), metrics, prod, capacity_map)
                cols = (ND_NAMES + ["Handling Capacity"] + [f"{labels[0]} - {h}" for h in [m[0] for m in metrics]]
                        + [f"{labels[1]} - {h}" for h in [m[0] for m in metrics]]
                        + [f"{h} Comparison" for h in [m[0] for m in metrics]])
                previews[ws.title] = (title, pd.DataFrame(table, columns=cols), fm)
            elif prod in early or prod in late:
                notes.append(f"{prod}: files are needed for both periods - not in the comparison {labels[0]} vs {labels[1]}.")

    for k in have:
        add_single(A[k], txt(D[k]), f"P{k} " if len(have) > 1 else "")
    added = None
    if A.get(2) and A.get(3):
        add_cmp(A[2], A[3], ("Period 2", "Period 3"), (txt(D[2]), txt(D[3])), "P2vP3 ")
        added = {p: hq_add([A[2][p], A[3][p]]) for p in ND_PRODUCTS if p in A[2] and p in A[3]}
        add_single(added, period_text_1(D[2], D[3]), "P2+P3 ")
    if A.get(1):
        late = None
        if added is not None:
            late, lab, pre, rng = added, "Period 2+3", "P1v(P2+P3) ", period_text_1(D[2], D[3])
        elif A.get(2) or A.get(3):
            k = 2 if A.get(2) else 3
            late, lab, pre, rng = A[k], f"Period {k}", f"P1vP{k} ", txt(D[k])
        if late:
            add_cmp(A[1], late, ("Period 1", lab), (txt(D[1]), rng), pre)
    if not previews:
        raise ValueError("Nothing to make.")
    return to_bytes(wb), previews, notes


def nd_pairs(A, D):
    """Comparisons available for the slides -> {label: (earlier products, later products, earlier dates, later dates)}."""
    txt = lambda t: range_text(t[0], t[1])
    added = None
    if A.get(2) and A.get(3):
        added = {p: hq_add([A[2][p], A[3][p]]) for p in ND_PRODUCTS if p in A[2] and p in A[3]}
    out = {}
    if A.get(1) and added:
        out["Period 1 vs Period 2+3 (added)"] = (A[1], added, txt(D[1]), period_text_1(D[2], D[3]))
    for a, b in ((1, 2), (1, 3), (2, 3)):
        if A.get(a) and A.get(b):
            out[f"Period {a} vs Period {b}"] = (A[a], A[b], txt(D[a]), txt(D[b]))
    return out


def make_nd_ppt(early, later, ranges, wording, groups, bench, rows_per=18, max_rows=0, worst_first=False,
                max_slides=200):
    """Comparison slides (as in the review deck): for each group a Delivery slide and a Return & Redirection slide.
    bench = {group: (delivery benchmark, return+redirection benchmark)} as text or None.
    -> (pptx bytes, notes, number of slides)."""
    from pptx import Presentation
    from pptx.util import Inches
    notes, plan = [], []
    for prod in ND_SLIDE_ORDER:
        if prod not in groups:
            continue
        if prod not in early or prod not in later:
            if prod in early or prod in later:
                notes.append(f"{ND_SLIDE[prod]}: files are needed for both periods - no slides.")
            continue
        for kind, what, sort, desc, bm in (("delivery", "Actual Delivery", 4, not worst_first, bench.get(prod, (None, None))[0]),
                                           ("redrt", "Return & Redirection", 11, worst_first, bench.get(prod, (None, None))[1])):
            nh, table = trio_table("Office", early[prod], later[prod], False, sort, desc, 1)   # % on Invoiced
            data, total = table[:-1], table[-1]
            if not data:
                continue
            cut = bool(max_rows) and len(data) > max_rows
            data = data[:max_rows] if cut else data
            plan.append((f"{ND_SLIDE[prod]}\u2013 {what} -{wording}", bm, nh,
                         [data[i:i + rows_per] for i in range(0, len(data), rows_per)], total, kind, cut))
    n_slides = sum(len(p[3]) for p in plan)
    if not n_slides:
        raise ValueError(" ".join(notes) or "No slides could be made.")
    if n_slides > max_slides:
        raise ValueError(f"That would be {n_slides} slides (limit {max_slides}). Set 'Max rows per table' or a larger "
                         "'Rows per slide'.")
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for title, bm, nh, pages, total, kind, cut in plan:
        for i, rows in enumerate(pages):
            t = title + (f" ({i + 1}/{len(pages)})" if len(pages) > 1 else "")
            _ppt_slide(prs, t, "", bm, ranges, "Office", nh, rows, total if i == len(pages) - 1 else None, kind, cut)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue(), notes, n_slides


def nd_text_periods(A, D):
    """Periods the texts can be made for -> {label: (products, date text)}."""
    one = lambda t: f"{t[0]:%d.%m.%Y} ({t[0]:%A})" if t[0] == t[1] else range_text(t[0], t[1])
    out = {f"Period {k}": (A[k], one(D[k])) for k in (1, 2, 3) if A.get(k)}
    if A.get(2) and A.get(3):
        added = {p: hq_add([A[2][p], A[3][p]]) for p in ND_PRODUCTS if p in A[2] and p in A[3]}
        out["Period 2+3 (added)"] = (added, period_text_1(D[2], D[3]))
    return out


def nd_text_sec(d, date_text):
    """One group of offices -> the section structure make_text() works on (all % on Invoiced)."""
    items, tot = [], [0.0] * 5
    pc = lambda c: {"succ": pct2(sd(c[2], c[1])), "redir": pct2(sd(c[3], c[1])), "ret": pct2(sd(c[4], c[1])),
                    "overall": pct2(sd(c[2] + c[3] + c[4], c[1]))}
    for v in d.values():
        c = v[2]
        tot = [a + b for a, b in zip(tot, c)]
        if c[1] > 0:
            items.append((v[0], pc(c)))
    return {"title": "", "items": items, "total": pc(tot), "date_text": date_text}


def nd_texts(prod_dict, date_text, opts):
    """-> [(tab name, text or None)] for NDCs, DCs and 24 Speed Post (NDCs + DCs)."""
    out = []
    for kind, prod, label in (("ndc", "NDCs", "NDCs"), ("dc", "DCs", "DCs"), ("24", "24 NDC DC", "24 Speed Post")):
        try:
            text = (make_text(kind, nd_text_sec(prod_dict[prod], date_text), datetime.date.today(), *opts[kind])
                    if prod in prod_dict else None)
        except ValueError:
            text = None
        out.append((label, text))
    return out


# ---------- 2) Compare two report files ----------
def parse_block(raw, hdr, name_col):
    roles = {}
    for j in range(name_col + 1, raw.shape[1]):
        h = raw.iat[hdr, j]
        t = norm(h) if isinstance(h, str) else ""
        if not t or "%" in t or "(" in t:
            continue
        role = ("rec" if t.startswith("received") else "inv" if t.startswith("invoiced") else
                "dl" if "deliver" in t else "rd" if "redirect" in t else "rt" if "return" in t else None)
        if role:
            roles.setdefault(role, j)
    if all(k in roles for k in ("rec", "inv", "dl", "rd", "rt")):
        cols = [roles[k] for k in ("rec", "inv", "dl", "rd", "rt")]
    elif raw.shape[1] >= name_col + 6:
        cols = list(range(name_col + 1, name_col + 6))      # fallback: fixed positions
    else:
        return None
    title = None
    for k in range(1, 4):
        if hdr - k >= 0:
            title = next((x.strip() for x in raw.iloc[hdr - k] if isinstance(x, str) and x.strip()), None)
        if title:
            break
    rows, i = {}, hdr + 1
    while i < len(raw):
        n = raw.iat[i, name_col]
        if not isinstance(n, str) or not n.strip():
            if rows:
                break
        elif not n.strip().lower().startswith("total"):
            rows[" ".join(n.lower().split())] = (" ".join(n.split()), [to_num(raw.iat[i, c]) for c in cols])
        i += 1
    return title, rows, i


def read_blocks(xl, sheet):
    """All report tables on a sheet -> [(title, {key: (division, [5 counts])})]."""
    raw = xl.parse(sheet, header=None)
    blocks, i = [], 0
    while i < len(raw):
        col = next((j for j in range(min(4, raw.shape[1]))
                    if isinstance(raw.iat[i, j], str) and
                    (norm(raw.iat[i, j]).startswith("nameof") or norm(raw.iat[i, j]) in ("division", "region"))), None)
        res = parse_block(raw, i, col) if col is not None else None
        if res:
            blocks.append((res[0] or sheet, res[1]))
            i = res[2]
        else:
            i += 1
    return blocks


def compare_rows(r1, r2):
    keys = list(r2) + [k for k in r1 if k not in r2]
    out, t1, t2 = [], [0.0] * 5, [0.0] * 5
    for k in keys:
        name = (r2.get(k) or r1.get(k))[0]
        c1 = r1[k][1] if k in r1 else [0.0] * 5
        c2 = r2[k][1] if k in r2 else [0.0] * 5
        t1 = [a + b for a, b in zip(t1, c1)]
        t2 = [a + b for a, b in zip(t2, c2)]
        out.append((name, c1, c2))
    out.append(("Total", t1, t2))
    res = []
    for name, c1, c2 in out:
        m1, m2 = metrics(c1), metrics(c2)
        res.append((name, m1, m2, [m2[0] - m1[0]] + [m2[i] - m1[i] for i in (2, 4, 6, 8, 10, 11)]))
    return res


def comparison_title(t1, t2):
    m1, m2 = PERIOD.search(t1), PERIOD.search(t2)
    if m1 and m2:
        return f"Comparison {t2[:m2.start()].rstrip(' -')} -{m1.group(0)} vs {m2.group(0)}"
    return f"Comparison: {t1} vs {t2}"


def run_comparison(bytes1, bytes2):
    x1, x2 = pd.ExcelFile(io.BytesIO(bytes1)), pd.ExcelFile(io.BytesIO(bytes2))
    wb = Workbook()
    wb.remove(wb.active)
    previews, notes = {}, []
    for sh in x1.sheet_names:
        if sh not in x2.sheet_names:
            notes.append(f"Sheet '{sh}' is not in the later file - skipped.")
            continue
        a, b = read_blocks(x1, sh), read_blocks(x2, sh)
        if not a or not b:
            notes.append(f"Sheet '{sh}' does not look like a report sheet - skipped.")
            continue
        if len(a) != len(b):
            notes.append(f"Sheet '{sh}' has {len(a)} table(s) in the earlier file and {len(b)} in the later "
                         f"file - only the first {min(len(a), len(b))} are compared.")
        blocks = []
        for (t1, r1), (t2, r2) in zip(a, b):
            blocks.append((t1, t2, comparison_title(t1, t2), compare_rows(r1, r2)))
        build_comparison_sheet(wb.create_sheet(sh[:31]), blocks)
        previews[sh] = [(tc, pd.DataFrame([[r[0]] + r[3] for r in rows], columns=[NAME] + COMP_HEAD))
                        for _, _, tc, rows in blocks]
    if not previews:
        raise ValueError("No matching report sheets found in the two files.")
    return to_bytes(wb), previews, notes


# ---------- Streamlit screens ----------
def df_show(holder, obj):
    """Full-width table; works on old and new Streamlit versions."""
    data = obj.data if obj.__class__.__name__ == "Styler" else obj
    for c in data.columns:
        if str(c).lower().replace(".", "") == "sno":          # S.No. / S.no: text, so a blank Total row is fine
            data[c] = data[c].astype(str)
    try:
        holder.dataframe(obj, hide_index=True, width="stretch")
    except TypeError:
        holder.dataframe(obj, hide_index=True, use_container_width=True)


def login(st):
    try:
        users = dict(st.secrets["users"])
    except Exception:
        return True                      # no users configured -> no login screen
    if st.session_state.get("auth"):
        return True
    st.title("Login")
    with st.form("login"):
        u = st.text_input("Username")
        p = st.text_input("Password", type="password")
        if st.form_submit_button("Submit"):
            if u in users and hmac.compare_digest(str(users[u]), p):
                st.session_state["auth"] = True
                st.rerun()
            st.error("Wrong username or password")
    return False


def page_generate(st):
    sb = st.sidebar
    sb.divider()
    sb.header("Report Period")
    c1, c2 = sb.columns(2)
    today = datetime.date.today()
    d1 = c1.date_input("From", today.replace(day=1))
    d2 = c2.date_input("To", today)
    sb.divider()
    sb.header("Upload Report Files")
    up = lambda label, key: sb.file_uploader(label, type=["csv", "xlsx"], key=key)
    sb.subheader("1️⃣ All Products")
    ap_all, ap_bo = up("All Offices file", "ap_all"), up("BOs file (optional)", "ap_bo")
    sb.subheader("2️⃣ Speed Post Document (Speed Letter)")
    sl_all, sl_bo = up("All Offices file", "sl_all"), up("BOs file (optional)", "sl_bo")
    sb.subheader("3️⃣ Consolidated Parcels (Speed Parcel + Regd. Parcel)")
    sp_all, rp_all = up("Speed Parcel - All Offices", "sp_all"), up("Regd. Parcel - All Offices", "rp_all")
    sp_bo, rp_bo = up("Speed Parcel - BOs (optional)", "sp_bo"), up("Regd. Parcel - BOs (optional)", "rp_bo")

    st.title("Delivery Transit Analysis (D+0)")
    st.info("Upload the raw files from the sidebar to generate the D+0 reports.\n\n"
            "1) **All Products** - All Offices file, and optionally the BOs file (also gives BOs and Excluding-BOs).\n\n"
            "2) **Speed Post Document** - same pattern.\n\n"
            "3) **Consolidated Parcels** - Speed Parcel + Regd. Parcel are added together; "
            "Excluding-BOs = All Offices - BOs.")
    groups = [("All Products", "All Products", [ap_all], [ap_bo], 1),
              ("Speed Letter", "Speed Post Document", [sl_all], [sl_bo], 1),
              ("Parcels", "Consolidated Parcels", [sp_all, rp_all], [sp_bo, rp_bo], 2)]
    jobs = []
    try:
        for sheet, rname, alls, bos, need in groups:
            alls, bos = [f for f in alls if f], [f for f in bos if f]
            if not alls:
                continue
            if len(alls) < need or (bos and len(bos) < need):
                st.warning(f"{rname}: only some of the files were uploaded, so the figures are incomplete.")
            jobs.append((sheet, rname, [read_raw(f) for f in alls], [read_raw(f) for f in bos]))
    except Exception as e:
        st.error(f"Could not read the files: {e}")
        return
    if not jobs:
        return
    data, previews = make_reports(jobs, d1, d2)
    st.download_button("Download All Reports (Master Excel Workbook)", data,
                       "D0_Delivery_Reports.xlsx", XLSX, type="primary")
    fmt = {h: "{:.2%}" if i in PCT else "{:,.0f}" for i, h in enumerate(HEAD)}
    for tab, blocks in zip(st.tabs(list(previews)), previews.values()):
        for title, df in blocks:
            tab.subheader(title)
            df_show(tab, df.style.format(fmt))


def page_ndc_dc(st):
    sb = st.sidebar
    sb.divider()
    sb.header("Report Period")
    c1, c2 = sb.columns(2)
    today = datetime.date.today()
    d1 = c1.date_input("From", today.replace(day=1), key="nd_d1")
    d2 = c2.date_input("To", today, key="nd_d2")
    sb.divider()
    sb.header("Upload Report Files")
    f_ndc = sb.file_uploader("NDCs file", type=["csv", "xlsx"], key="ndc_file")
    f_dc = sb.file_uploader("DCs file", type=["csv", "xlsx"], key="dc_file")
    st.title("Delivery Transit Analysis (D+0) - NDCs / DCs")
    st.info("Upload the **NDCs** file and/or the **DCs** file from the sidebar. "
            "Each gets its own office-wise D+0 report, and both come in one master Excel.")
    jobs = []
    try:
        for sheet, f in [("NDCs", f_ndc), ("DCs", f_dc)]:
            if not f:
                continue
            offices, types = read_offices(f)
            if sheet == "NDCs" and types and "NDC" not in types:
                st.warning(f"{f.name} does not look like an NDC file (Office Type: {', '.join(sorted(types))}).")
            if sheet == "DCs" and "NDC" in types:
                st.warning(f"{f.name} looks like an NDC file - did you put it in the DCs box?")
            jobs.append((sheet, sheet, offices))
    except Exception as e:
        st.error(f"Could not read the files: {e}")
        return
    if not jobs:
        return
    data, previews = make_office_reports(jobs, d1, d2)
    st.download_button("Download NDC / DC Reports (Excel)", data, "NDC_DC_D0_Reports.xlsx", XLSX, type="primary")
    fmt = {h: "{:.2%}" if i in PCT else "{:,.0f}" for i, h in enumerate(HEAD)}
    for tab, blocks in zip(st.tabs(list(previews)), previews.values()):
        for title, df in blocks:
            tab.subheader(title)
            df_show(tab, df.style.format(fmt))


def read_day_hierarchy(f):
    """Read a D+0 raw export while retaining Division, Sub Division and Office hierarchy."""
    data = io.BytesIO(f.getvalue())
    df = pd.read_csv(data) if f.name.lower().endswith(".csv") else pd.read_excel(data)
    required = ["Division Name", "Office Name", "Received", "D0 Redirected"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"{f.name}: missing required columns: {', '.join(missing)}")
    for c in ("Sub Division Name", "office_id", "Office Type", "Same Day Invoiced"):
        if c not in df.columns:
            df[c] = "" if c != "Same Day Invoiced" else 0
    for c in ("Received", "D0 Redirected", "Same Day Invoiced"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    for c in ("Division Name", "Sub Division Name", "Office Name"):
        df[c] = df[c].fillna("").astype(str).str.split().str.join(" ")
    df["office_id"] = df["office_id"].fillna("").astype(str)
    # A source can contain multiple product/customer rows for one office; combine them.
    group_cols = ["Division Name", "Sub Division Name", "office_id", "Office Name"]
    g = df.groupby(group_cols, sort=False, dropna=False)[["Received", "D0 Redirected", "Same Day Invoiced"]].sum().reset_index()
    out = []
    for r in g.to_dict("records"):
        office = r["Office Name"]
        if not office:
            continue
        ident = r["office_id"] or "|".join([r["Division Name"], r["Sub Division Name"], office])
        out.append({"id": ident, "div": r["Division Name"], "sub": r["Sub Division Name"],
                    "office": office, "received": float(r["Received"]),
                    "redirected": float(r["D0 Redirected"]), "invoiced": float(r["Same Day Invoiced"])})
    if not out:
        raise ValueError(f"{f.name}: no office rows found.")
    return out


REDIR_LEVELS = {"Division-wise": "Division", "Sub Division-wise": "Sub Division", "Office-wise": "Office"}
REDIR_SORTS = ["% Inc/Dec", "Period 3 - Redirection %", "Period 2 - Redirection %",
               "Division Name (A-Z)", "Sub Division / Office Name (A-Z)",
               "Period 2 - Received", "Period 3 - Received",
               "Period 2 - Redirected", "Period 3 - Redirected"]


def aggregate_redirection(rows, level):
    """Aggregate raw office rows at Division, Sub Division or Office level."""
    out = {}
    for r in rows:
        if level == "Division":
            key = (r["div"],)
            labels = (r["div"], "")
        elif level == "Sub Division":
            key = (r["div"], r["sub"] or f"{r['div']} (no sub division)")
            labels = (r["div"], key[1])
        else:
            key = (r["div"], r["sub"], r["id"])
            labels = (r["div"], r["office"])
        if key not in out:
            out[key] = {"division": labels[0], "label": labels[1], "received": 0.0, "redirected": 0.0}
        out[key]["received"] += r["received"]
        out[key]["redirected"] += r["redirected"]
    return out


def make_redirection_level_rows(p1, p2, level, sort_by, descending):
    a, b = aggregate_redirection(p1, level), aggregate_redirection(p2, level)
    keys = list(dict.fromkeys(list(a) + list(b)))
    rows = []
    for key in keys:
        x, y = a.get(key, {}), b.get(key, {})
        division = (x or y).get("division", "")
        label = (x or y).get("label", "")
        r1, d1 = x.get("received", 0.0), x.get("redirected", 0.0)
        r2, d2 = y.get("received", 0.0), y.get("redirected", 0.0)
        p1_pct, p2_pct = sd(d1, r1), sd(d2, r2)
        rows.append({"key": key, "division": division, "label": label,
                     "r1": r1, "d1": d1, "p1": p1_pct,
                     "r2": r2, "d2": d2, "p2": p2_pct, "change": p2_pct-p1_pct})
    sort_map = {
        "% Inc/Dec": lambda r: r["change"],
        "Later date - Redirection %": lambda r: r["p2"],
        "Earlier date - Redirection %": lambda r: r["p1"],
        "Division Name (A-Z)": lambda r: r["division"].lower(),
        "Sub Division / Office Name (A-Z)": lambda r: r["label"].lower(),
        "Earlier date - Received": lambda r: r["r1"],
        "Later date - Received": lambda r: r["r2"],
        "Earlier date - Redirected": lambda r: r["d1"],
        "Later date - Redirected": lambda r: r["d2"],
    }
    rows.sort(key=sort_map.get(sort_by, lambda r: r["change"]), reverse=descending)
    totals = {k: sum(r[k] for r in rows) for k in ("r1", "d1", "r2", "d2")}
    totals["p1"] = sd(totals["d1"], totals["r1"])
    totals["p2"] = sd(totals["d2"], totals["r2"])
    totals["change"] = totals["p2"] - totals["p1"]
    return rows, totals


def redirection_preview_table(rows, total, level):
    name_head = "Sub Division Name" if level == "Sub Division" else "Office Name" if level == "Office" else None
    cols = ["S.No.", "Division Name"] + ([name_head] if name_head else []) + [
        "Earlier Received", "Earlier Redirected", "Earlier Redirection %",
        "Later Received", "Later Redirected", "Later Redirection %", "% Inc/Dec"]
    table = []
    for i, r in enumerate(rows, 1):
        base = [i, r["division"]]
        if name_head:
            base.append(r["label"])
        table.append(base + [r["r1"], r["d1"], r["p1"], r["r2"], r["d2"], r["p2"], r["change"]])
    base = ["", "Total"]
    if name_head:
        base.append("HQR")
    table.append(base + [total["r1"], total["d1"], total["p1"], total["r2"], total["d2"], total["p2"], total["change"]])
    return cols, table


def write_redirection_level_sheet(ws, title, d1, d2, level, rows, total):
    cols, table = redirection_preview_table(rows, total, level)
    label_count = 2 if level == "Division" else 3
    n = 3  # Received, Redirected, Redirection % per date
    c1, c2, cchange = label_count + 1, label_count + 1 + n, label_count + 1 + 2*n
    def put(r, c, value, fill=None, bold=False, color=None, fmt=None, size=11):
        cell = ws.cell(r, c, value)
        cell.border = BOX
        cell.font = Font(name="Calibri", size=size, bold=bold, color=color)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if fill: cell.fill = fill
        if fmt: cell.number_format = fmt
    put(1, 1, title, bold=True, size=18)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=label_count)
    put(1, c1, f"{d1:%d.%m.%Y}", BLUE, True, size=16)
    ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c1+n-1)
    put(1, c2, f"{d2:%d.%m.%Y}", CREAM, True, size=16)
    ws.merge_cells(start_row=1, start_column=c2, end_row=1, end_column=c2+n-1)
    put(1, cchange, "", GOOD)
    for j, h in enumerate(cols[:label_count], 1):
        put(2, j, h, YELLOW, True)
    metric_heads = ["Received", "Redirected", "Redirection %"]
    for base, fill in ((c1, BLUE), (c2, CREAM)):
        for j, h in enumerate(metric_heads): put(2, base+j, h, fill, True)
    put(2, cchange, "% Inc/Dec", BAD, True, color="C00000")
    for i, row in enumerate(table, 3):
        is_total = i == len(table) + 2
        for j, value in enumerate(row, 1):
            fill = YELLOW if is_total else (BLUE if c1 <= j < c2 else CREAM if c2 <= j < cchange else None)
            fmt = "0.00%" if j in (c1+2, c2+2, cchange) else ("#,##0" if j >= c1 else None)
            color = None
            if j == cchange:
                fill, color = ((GOOD, "006100") if value < 0 else (BAD, "9C0006") if value > 0 else (fill, None))
            put(i, j, value, fill, is_total, color, fmt)
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 34, 32
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 26
    if label_count == 3: ws.column_dimensions["C"].width = 30
    for col in range(label_count+1, cchange+1): ws.column_dimensions[L(col)].width = 16
    ws.freeze_panes = f"{L(label_count+1)}3"
    ws.sheet_view.showGridLines = False


def redirection_level_workbook(title, d1, d2, all_rows1, all_rows2, levels, sort_by, descending):
    wb = Workbook()
    wb.remove(wb.active)
    previews = {}
    for level in levels:
        rows, total = make_redirection_level_rows(all_rows1, all_rows2, level, sort_by, descending)
        sheet_name = {"Division": "Division-wise", "Sub Division": "Sub Division-wise", "Office": "Office-wise"}[level]
        ws = wb.create_sheet(sheet_name)
        write_redirection_level_sheet(ws, title, d1, d2, level, rows, total)
        cols, table = redirection_preview_table(rows, total, level)
        previews[sheet_name] = pd.DataFrame(table, columns=cols)
    return to_bytes(wb), previews



def make_redirection_level_rows_3p(period_rows, level, sort_by, descending):
    """Aggregate up to three periods; Period 2 vs Period 3 drives Inc/Dec."""
    aggs = [aggregate_redirection(rows, level) if rows is not None else {} for rows in period_rows]
    keys = list(dict.fromkeys(k for agg in aggs for k in agg))
    rows = []
    for key in keys:
        entries = [agg.get(key, {}) for agg in aggs]
        meta = next((x for x in entries if x), {})
        item = {"key": key, "division": meta.get("division", ""), "label": meta.get("label", "")}
        for idx, entry in enumerate(entries, 1):
            received = entry.get("received", 0.0)
            redirected = entry.get("redirected", 0.0)
            item[f"r{idx}"] = received
            item[f"d{idx}"] = redirected
            item[f"p{idx}"] = sd(redirected, received)
        # Compare the last two supplied periods. If Period 1 is omitted,
        # the two uploaded files are still treated as Period 2 and Period 3.
        rows.append(item)
    count = len(period_rows)
    latest, previous = count, count - 1
    for item in rows:
        item["change"] = item[f"p{latest}"] - item[f"p{previous}"]
    sort_map = {
        "% Inc/Dec": lambda r: r["change"],
        "Period 3 - Redirection %": lambda r: r[f"p{latest}"],
        "Period 2 - Redirection %": lambda r: r[f"p{previous}"],
        "Division Name (A-Z)": lambda r: r["division"].lower(),
        "Sub Division / Office Name (A-Z)": lambda r: r["label"].lower(),
        "Period 2 - Received": lambda r: r[f"r{previous}"],
        "Period 3 - Received": lambda r: r[f"r{latest}"],
        "Period 2 - Redirected": lambda r: r[f"d{previous}"],
        "Period 3 - Redirected": lambda r: r[f"d{latest}"],
    }
    rows.sort(key=sort_map.get(sort_by, lambda r: r["change"]), reverse=descending)
    totals = {}
    for idx in range(1, len(period_rows) + 1):
        totals[f"r{idx}"] = sum(r[f"r{idx}"] for r in rows)
        totals[f"d{idx}"] = sum(r[f"d{idx}"] for r in rows)
        totals[f"p{idx}"] = sd(totals[f"d{idx}"], totals[f"r{idx}"])
    totals["change"] = totals[f"p{len(period_rows)}"] - totals[f"p{len(period_rows)-1}"]
    return rows, totals


def redirection_preview_table_3p(rows, total, level, period_labels):
    name_head = "Sub Division Name" if level == "Sub Division" else "Office Name" if level == "Office" else None
    cols = ["S.No.", "Division Name"] + ([name_head] if name_head else [])
    for label in period_labels:
        cols += [f"{label} Received", f"{label} Redirected", f"{label} Redirection %"]
    cols += ["% Inc/Dec (Period 3 - Period 2)"]
    table = []
    for i, r in enumerate(rows, 1):
        base = [i, r["division"]]
        if name_head: base.append(r["label"])
        for idx in range(1, len(period_labels)+1):
            base += [r[f"r{idx}"], r[f"d{idx}"], r[f"p{idx}"]]
        base += [r["change"]]
        table.append(base)
    base = ["", "Total"]
    if name_head: base.append("HQR")
    for idx in range(1, len(period_labels)+1):
        base += [total[f"r{idx}"], total[f"d{idx}"], total[f"p{idx}"]]
    base += [total["change"]]
    table.append(base)
    return cols, table


def write_redirection_level_sheet_3p(ws, title, period_dates, level, rows, total):
    period_labels = [d.strftime("%d.%m.%Y") for d in period_dates]
    cols, table = redirection_preview_table_3p(rows, total, level, period_labels)
    label_count = 2 if level == "Division" else 3
    n = 3
    period_count = len(period_dates)
    change_col = label_count + period_count*n + 1
    def put(r, c, value, fill=None, bold=False, color=None, fmt=None, size=11):
        cell = ws.cell(r, c, value)
        cell.border = BOX
        cell.font = Font(name="Calibri", size=size, bold=bold, color=color)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if fill: cell.fill = fill
        if fmt: cell.number_format = fmt
    put(1, 1, title, bold=True, size=18)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=label_count)
    fills = [BLUE, CREAM, PatternFill("solid", fgColor="E2F0D9")]
    for idx, d in enumerate(period_dates):
        base = label_count + 1 + idx*n
        put(1, base, d.strftime("%d.%m.%Y"), fills[idx], True, size=16)
        ws.merge_cells(start_row=1, start_column=base, end_row=1, end_column=base+n-1)
    put(1, change_col, "", GOOD)
    for j, h in enumerate(cols[:label_count], 1): put(2, j, h, YELLOW, True)
    metric_heads = ["Received", "Redirected", "Redirection %"]
    for idx in range(period_count):
        base = label_count + 1 + idx*n
        for j, h in enumerate(metric_heads): put(2, base+j, h, fills[idx], True)
    put(2, change_col, "% Inc/Dec", BAD, True, color="C00000")
    for i, row in enumerate(table, 3):
        is_total = i == len(table) + 2
        for j, value in enumerate(row, 1):
            fill = YELLOW if is_total else None
            if not is_total and label_count < j < change_col:
                period_idx = (j-label_count-1)//n
                fill = fills[period_idx]
            fmt = "0.00%" if (j > label_count and (j-label_count-1)%3 == 2 and j < change_col) or j == change_col else ("#,##0" if j > label_count else None)
            color = None
            if j == change_col:
                fill, color = ((GOOD, "006100") if value < 0 else (BAD, "9C0006") if value > 0 else (fill, None))
            put(i, j, value, fill, is_total, color, fmt)
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 34, 32
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 26
    if label_count == 3: ws.column_dimensions["C"].width = 30
    for col in range(label_count+1, change_col+1): ws.column_dimensions[L(col)].width = 16
    ws.freeze_panes = f"{L(label_count+1)}3"
    ws.sheet_view.showGridLines = False


def redirection_level_workbook_3p(title, period_dates, period_rows, levels, sort_by, descending):
    wb = Workbook()
    wb.remove(wb.active)
    previews = {}
    labels = [d.strftime("%d.%m.%Y") for d in period_dates]
    for level in levels:
        rows, total = make_redirection_level_rows_3p(period_rows, level, sort_by, descending)
        sheet_name = {"Division": "Division-wise", "Sub Division": "Sub Division-wise", "Office": "Office-wise"}[level]
        ws = wb.create_sheet(sheet_name)
        write_redirection_level_sheet_3p(ws, title, period_dates, level, rows, total)
        cols, table = redirection_preview_table_3p(rows, total, level, labels)
        previews[sheet_name] = pd.DataFrame(table, columns=cols)
    return to_bytes(wb), previews

def page_day(st):
    sb = st.sidebar
    sb.divider()
    sb.header("Dates")
    today = datetime.date.today()
    d0 = sb.date_input("Period 1 date (optional)", today - datetime.timedelta(days=3), key="dd_d0")
    d1 = sb.date_input("Period 2 date", today - datetime.timedelta(days=2), key="dd_d1")
    d2 = sb.date_input("Period 3 date (latest)", today - datetime.timedelta(days=1), key="dd_d2")
    sb.divider()
    sb.header("Upload Report Files")
    f0 = sb.file_uploader("Period 1 file (optional; shown for reference)", type=["csv", "xlsx"], key="dd_f0")
    f1 = sb.file_uploader("Period 2 file", type=["csv", "xlsx"], key="dd_f1")
    f2 = sb.file_uploader("Period 3 file (latest; compared with Period 2)", type=["csv", "xlsx"], key="dd_f2")
    sb.divider()
    sb.header("Offices and Format")
    grp = sb.selectbox("Offices to include", [ALL_OFFICES] + list(GROUPS) + [LIST_GROUP], key="dd_grp")
    is_all, is_list, names = grp == ALL_OFFICES, grp == LIST_GROUP, OFFICES_26
    if is_list:
        text = sb.text_area("Offices (one per line - edit to change the list)", "\n".join(OFFICES_26),
                            height=320, key="dd_list")
        names = [x.strip() for x in text.splitlines() if x.strip()]
    fmt = sb.selectbox("Report format", FORMATS, index=1 if is_list else 0, key="dd_format")
    selected_levels = ["Office"]
    if fmt == FORMATS[0]:
        chosen = sb.multiselect("Report level", list(REDIR_LEVELS), default=["Office-wise"], key="dd_redir_levels")
        selected_levels = [REDIR_LEVELS[x] for x in REDIR_LEVELS if x in chosen]
    sort_by = sb.selectbox("Sort rows by", REDIR_SORTS if fmt == FORMATS[0] else MISSENT_SORT,
                           index=0 if fmt == FORMATS[0] else 0, key="dd_sort")
    order = sb.radio("Order", ORDERS, index=0 if fmt == FORMATS[0] else 1, key="dd_order")
    title = sb.text_input("Report title", "Speed Post Document", key="dd_title")
    st.title("Day-wise Comparison - Redirection / Missent")
    st.info("Upload Period 2 and Period 3 raw files; Period 1 is optional and shown as an additional reference column group. "
            "The % Inc/Dec is calculated from Period 3 minus Period 2. Choose All offices, DCs, NDCs, NDCs + DCs, "
            "or the custom office list. For Redirection, select Division-wise, Sub Division-wise and/or Office-wise output. "
            "Each uploaded period shows Received, Redirected and Redirection %. A decrease is highlighted green and an increase red.")
    if not (f1 and f2):
        return
    try:
        if fmt == FORMATS[0]:
            raw1, raw2 = read_day_hierarchy(f1), read_day_hierarchy(f2)
            if is_list:
                wanted = {okey(n) for n in names}
                raw1 = [r for r in raw1 if okey(r["office"]) in wanted]
                raw2 = [r for r in raw2 if okey(r["office"]) in wanted]
            elif not is_all:
                rx = GROUPS[grp]
                raw1 = [r for r in raw1 if rx.search(r["office"])]
                raw2 = [r for r in raw2 if rx.search(r["office"])]
            if not raw1 or not raw2:
                raise ValueError("No matching offices were found in one of the uploaded files. Check the office selection.")
            if not selected_levels:
                st.warning("Select at least one report level.")
                return
            period_rows = [read_day_hierarchy(f0) if f0 else None, raw1, raw2]
            if f0:
                period_rows[0] = [r for r in period_rows[0] if (is_all or (okey(r["office"]) in {okey(n) for n in names} if is_list else GROUPS[grp].search(r["office"]))) ]
            # Apply the same office selection to the two required periods.
            if is_list:
                wanted = {okey(n) for n in names}
                period_rows = [([r for r in rr if okey(r["office"]) in wanted] if rr is not None else None) for rr in period_rows]
            elif not is_all:
                rx = GROUPS[grp]
                period_rows = [([r for r in rr if rx.search(r["office"])] if rr is not None else None) for rr in period_rows]
            if any(rr is not None and not rr for rr in period_rows):
                raise ValueError("No matching offices were found in one of the uploaded files. Check the office selection.")
            period_dates = ([d0, d1, d2] if f0 else [d1, d2])
            active_rows = ([period_rows[0], period_rows[1], period_rows[2]] if f0 else [period_rows[1], period_rows[2]])
            # The optional first period is retained in the report, but only Period 2 vs Period 3 is compared.
            data, previews = redirection_level_workbook_3p(title, period_dates, active_rows, selected_levels, sort_by,
                                                           order == ORDERS[1])
            st.caption(f"{sum(len(rr) for rr in active_rows)} office-period records; "
                       f"{len(previews)} report sheet(s). Period 3 minus Period 2 is used for Inc/Dec.")
            st.download_button("Download Redirection Comparison (Excel)", data,
                               "Redirection_Comparison.xlsx", XLSX, type="primary")
            if len(previews) > 1:
                views = list(zip(st.tabs(list(previews)), previews.items()))
            else:
                views = [(st.container(), next(iter(previews.items())))]
            for holder, (sheet_name, df) in views:
                holder.subheader(sheet_name)
                styled = df.style.format({c: "{:.2%}" for c in df.columns if "%" in c}, na_rep="")
                df_show(holder, styled)
            return

        # Preserve the existing Missent comparison behaviour and its one-sheet output.
        o1, o2 = read_offices(f1)[0], read_offices(f2)[0]
        if is_list:
            (g1, m1), (g2, m2) = pick_list(o1, names), pick_list(o2, names)
            if not names or len(m1) == len(g1) or len(m2) == len(g2):
                raise ValueError("none of the listed offices were found in one of the files")
        elif is_all:
            g1 = {" ".join(n.lower().split()): (n, dv, c) for n, dv, c in o1}
            g2 = {" ".join(n.lower().split()): (n, dv, c) for n, dv, c in o2}
            m1, m2 = [], []
            if not g1 or not g2:
                raise ValueError("no office records were found in one of the files")
        else:
            g1, g2, m1, m2 = pick_group(o1, GROUPS[grp]), pick_group(o2, GROUPS[grp]), [], []
            if not g1 or not g2:
                raise ValueError("no matching offices found in one of the files")
        mrows, mtotal = missent_rows(g1, g2, sort_by, order == ORDERS[1])
    except Exception as e:
        st.error(f"Could not make the comparison: {e}")
        return
    for lab, miss in (("earlier", m1), ("later", m2)):
        if miss:
            st.warning(f"Not found in the {lab} date file (counted as zero): " + ", ".join(miss))
    lab1, lab2 = f"{d1:%d.%m.%Y}", f"{d2:%d.%m.%Y}"
    st.caption(f"{len(mrows)} offices compared.")
    st.download_button("Download Missent Comparison (Excel)",
                       missent_workbook(f"Missent Comparison for {title}", lab1, lab2, mrows, mtotal),
                       "Missent_Comparison.xlsx", XLSX, type="primary")
    cols = (["S.no", "Office Name"] + [f"{lab} - {h}" for lab in (lab1, lab2)
                                      for h in ("Same Day Invoiced", "D0 Redirected", "%Missent")]
            + ["Increase/Decrease"])
    table = [[i + 1, r[0]] + r[1] for i, r in enumerate(mrows)] + [["", "Total"] + mtotal[1]]
    sty = pd.DataFrame(table, columns=cols).style.format(
        {c: "{:.2%}" if ("%" in c or c == "Increase/Decrease") else "{:,.0f}" for c in cols[2:]})
    mapper = getattr(sty, "map", None) or sty.applymap
    sty = mapper(lambda v: "color: red" if v > 1e-9 else "color: green" if v < -1e-9 else "",
                 subset=["Increase/Decrease"])
    df_show(st, sty)


def hq_uploaders(sb, prefix, label, expanded=False):
    """The three upload sections (All Products / Speed Letter / Parcels) inside an expander."""
    ex = sb.expander(label, expanded=expanded)
    up = lambda lab, key: ex.file_uploader(lab, type=["csv", "xlsx"], key=f"{prefix}_{key}")
    ex.subheader("1️⃣ All Products")
    f = {"ap_all": up("All Offices file", "ap_all"), "ap_bo": up("BOs file (optional)", "ap_bo")}
    ex.subheader("2️⃣ Speed Post Document (Speed Letter)")
    f.update(sl_all=up("All Offices file", "sl_all"), sl_bo=up("BOs file (optional)", "sl_bo"))
    ex.subheader("3️⃣ Consolidated Parcels (Speed Parcel + Regd. Parcel)")
    f.update(sp_all=up("Speed Parcel - All Offices", "sp_all"), rp_all=up("Regd. Parcel - All Offices", "rp_all"),
             sp_bo=up("Speed Parcel - BOs (optional)", "sp_bo"), rp_bo=up("Regd. Parcel - BOs (optional)", "rp_bo"))
    return f


def hq_read_period(st, f, tag):
    """Uploaded files of one period -> {sheet: (report name, [All rows], [BO rows], level rank)}."""
    out = {}
    for sheet, rname, ak, bk, need in HQ_GROUPS:
        alls, bos = [f[k] for k in ak if f[k]], [f[k] for k in bk if f[k]]
        if not alls:
            continue
        if len(alls) < need or (bos and len(bos) < need):
            st.warning(f"{tag} - {rname}: only some of the files were uploaded, so the figures are incomplete.")
        ra, rb = [read_hq(x) for x in alls], [read_hq(x) for x in bos]
        out[sheet] = (rname, [x[0] for x in ra], [x[0] for x in rb], min(x[1] for x in ra + rb))
    return out



def hq_performance_message(period_data, date_label, targets):
    """Build WhatsApp-ready Delivery Transit Analysis text from one reporting period.
    Percentage denominator follows the sample message: Invoiced.
    """
    # Keys here must match the report names returned by hq_read_period().
    # Each period stores one consolidated record per product group:
    # (report name, all-office rows, BO rows, level rank).
    product_specs = [
        ("All Products", ["All Products"], ["All Products"], targets["all"]),
        ("Speed Post Document", ["Speed Letter"], ["Speed Letter"], targets["document"]),
        ("Parcel", ["Parcels"], ["Parcels"], targets["parcel"]),
    ]

    def aggregate_keys(keys, rows_kind):
        aggregates = []
        for key in keys:
            if key not in period_data:
                continue
            record = period_data[key]
            row_groups = record[1] if rows_kind == "all" else record[2]
            if not row_groups:
                continue

            # hq_read_period stores one row-list per uploaded source file:
            # record[1] = [rows_from_file_1, rows_from_file_2, ...].
            # Aggregate each source separately, then combine by Division.
            # Also accept a flat row-list defensively for older callers.
            if isinstance(row_groups[0], dict):
                row_groups = [row_groups]
            for rows in row_groups:
                if rows:
                    aggregates.append(hq_aggregate(rows, "Division"))
        return hq_add(aggregates) if aggregates else {}

    def total_counts(agg):
        return [sum(v[2][i] for v in agg.values()) for i in range(5)]

    def pct_metrics(counts):
        m = hq_metrics(counts, False)  # percentages based on invoiced, matching sample report
        return m[4] * 100, m[6] * 100, m[8] * 100

    def fmt(v):
        return f"{v:.2f}%"

    sections = []
    for product, all_keys, bo_keys, target in product_specs:
        all_data = aggregate_keys(all_keys, "all")
        if not all_data:
            continue
        bo_data = aggregate_keys(bo_keys, "bo")
        scopes = [("All offices", all_data)]
        if bo_data:
            scopes += [("B.Os", bo_data), ("Excluding B.O", hq_sub(all_data, bo_data))]

        lines = [
            f"This is regarding the Delivery Transit Analysis report (*{product}*) from: *{date_label}*",
            "",
        ]
        for idx, (scope_name, scope_data) in enumerate(scopes, 1):
            succ, redir, ret = pct_metrics(total_counts(scope_data))
            lines += [
                "",
                f"{idx}. Delivery Performance *{product} -{scope_name}*:",
                f"* Successful Daily Target : {target['success']:g}%",
                f"* Achieved Successful Delivery: {fmt(succ)}",
                "",
                f"* Redirection Target : {target['redirection']:g}%",
                f"* Redirection Percentage: {fmt(redir)}",
                "",
                f"* Return Target : {target['return']:g}%",
                f"* Return Percentage: {fmt(ret)}",
            ]
            poor = []
            for name, item in scope_data.items():
                ds, dr, rt = pct_metrics(item[2])
                if ds < target["success"]:
                    poor.append((name, ds))
            poor.sort(key=lambda x: (x[1], x[0].lower()))
            if poor:
                lines += ["", "*Poor Performing Division*"]
                lines.extend(f"* {name}: {fmt(value)}" for name, value in poor)
        lines += [
            "",
            f"All the Divisions are requested to ensure *{target['success']:g}%* of Successful delivery performance on a daily basis and take action to curtail the Redirection and Return."
        ]
        sections.append((product, "\n".join(lines)))
    return dict(sections)


def hq_target_controls(sb):
    """Editable default targets for each HQ D+0 product group."""
    defaults = {
        "all": ("All Products", 85.0, 2.0, 10.0),
        "document": ("Speed Post Document", 85.0, 2.0, 10.0),
        "parcel": ("Parcels", 85.0, 3.0, 2.0),
    }
    targets = {}
    sb.divider()
    with sb.expander("Delivery Performance Targets (editable)", expanded=True):
        sb.caption("Change these targets whenever Directorate instructions are revised.")
        for key, (label, success, redirection, returned) in defaults.items():
            sb.markdown(f"**{label}**")
            c1, c2, c3 = sb.columns(3)
            targets[key] = {
                "success": c1.number_input("Successful %", min_value=0.0, max_value=100.0,
                                           value=success, step=0.5, key=f"hq_target_{key}_success"),
                "redirection": c2.number_input("Redirection %", min_value=0.0, max_value=100.0,
                                               value=redirection, step=0.5, key=f"hq_target_{key}_redirection"),
                "return": c3.number_input("Return %", min_value=0.0, max_value=100.0,
                                          value=returned, step=0.5, key=f"hq_target_{key}_return"),
            }
    return targets


def page_hq(st):
    sb = st.sidebar
    today = datetime.date.today()
    last_prev = today.replace(day=1) - datetime.timedelta(days=1)
    sb.divider()
    dates = {}
    for k, head, cap, d_from, d_to in [
            (1, "Period 1", "The base period. Period 2 (+ Period 3) is compared with it.", last_prev.replace(day=1), last_prev),
            (2, "Period 2", "", today.replace(day=1), today),
            (3, "Period 3 (optional)", "If given, Period 2 + Period 3 are added together and compared with Period 1.", today, today)]:
        sb.header(head)
        if cap:
            sb.caption(cap)
        ca, cb = sb.columns(2)
        dates[k] = (ca.date_input("From", d_from, key=f"hq_a{k}"), cb.date_input("To", d_to, key=f"hq_b{k}"))
    sb.divider()
    sb.header("Report Options")
    base = sb.radio("Percentages based on", ["Received", "Invoiced", "Both (two sets of sheets)"], key="hq_base")
    lv = sb.multiselect("Report level", list(LEVELS), default=["Division-wise"], key="hq_lv")
    sort_by = sb.selectbox("Sort by", list(SORT_OPTIONS), list(SORT_OPTIONS).index(SORT_DEFAULT), key="hq_sort")
    order = sb.radio("Order", ORDERS, key="hq_order")
    sort_on = sb.radio("Sort using (when comparing)", ["Earlier period", "Later period", "Comparison"], index=1,
                       key="hq_on")
    targets = hq_target_controls(sb)
    sb.divider()
    sb.header("Upload Report Files")
    sb.caption("Upload the export from the portal at any level. **Office Level** gives Division, Sub Division "
               "and Office wise reports; **Sub Division Level** gives Division and Sub Division wise; "
               "**Division Level** gives Division wise. Use the same level for all periods.")
    files = {1: hq_uploaders(sb, "hq1", "Period 1 files", True),
             2: hq_uploaders(sb, "hq2", "Period 2 files"),
             3: hq_uploaders(sb, "hq3", "Period 3 files (optional)")}

    st.title("HQ Delivery Transit Analysis (D+0)")
    st.info("Upload **Period 1** files to get the D+0 report. Add **Period 2** and it is compared with Period 1. "
            "Add **Period 3** as well and Period 2 + Period 3 are added together, and that total is compared "
            "with Period 1. The Excel has, for each of All Products, Speed Letter and Parcels: every period's "
            "report, Period 2 vs Period 3, Period 2 + Period 3 (addition only), and the comparison with Period 1. "
            "Comparison columns show later minus earlier (green = better, red = worse for the % columns).")
    if not lv:
        st.warning("Select at least one report level in the sidebar.")
        return
    try:
        P = {k: hq_read_period(st, files[k], f"Period {k}") for k in (1, 2, 3)}
    except Exception as e:
        st.error(f"Could not read the files: {e}")
        return
    if not any(P.values()):
        return
    bases = {"Received": [True], "Invoiced": [False]}.get(base, [True, False])
    try:
        data, previews, notes = make_hq_workbook(P, dates, [LEVELS[k] for k in LEVELS if k in lv], bases,
                                                 SORT_OPTIONS[sort_by], order == ORDERS[1],
                                                 ["Earlier period", "Later period", "Comparison"].index(sort_on))
    except Exception as e:
        st.error(f"Could not make the report: {e}")
        return
    for n in notes:
        st.warning(n)
    multi = sum(1 for k in P if P[k]) > 1
    st.download_button("Download HQ D+0 Reports (Master Excel Workbook)", data,
                       "HQ_D0_Multi_Period_Reports.xlsx" if multi else "HQ_D0_Reports.xlsx", XLSX, type="primary")
    st.caption(f"{len(previews)} sheets in the Excel.")
    if len(previews) > 6:
        pick = st.selectbox("Preview sheet", list(previews))
        views = [(st.container(), previews[pick])]
    else:
        views = list(zip(st.tabs(list(previews)), previews.values()))
    for holder, blocks in views:
        for title, df, fm in blocks:
            holder.subheader(title)
            fmt = {c: FMT_PY[f] for c, f in zip(df.columns, fm) if f}
            df_show(holder, df.style.format(fmt))

    # Build a Directorate-ready message from the latest uploaded reporting period.
    # If Period 2 and Period 3 are both uploaded, use their combined counts.
    message_period = {}
    message_dates = None
    if P.get(2) and P.get(3):
        message_dates = (dates[2][0], dates[3][1])
        for key in set(P[2]).intersection(P[3]):
            x, y = P[2][key], P[3][key]
            message_period[key] = (x[0], x[1] + y[1], (x[2] + y[2]) if x[2] and y[2] else [],
                                   min(x[3], y[3]))
    elif P.get(2):
        message_period, message_dates = P[2], dates[2]
    elif P.get(3):
        message_period, message_dates = P[3], dates[3]
    else:
        message_period, message_dates = P[1], dates[1]
    if message_period:
        message_date_label = range_text(message_dates[0], message_dates[1])
        messages = hq_performance_message(message_period, message_date_label, targets)
        st.subheader("Directorate Performance Message")
        st.caption("Each product has its own message tab. Use the copy icon on the text block to copy that message.")
        tab_names = ["All Products", "Speed Post Document", "Parcel"]
        tab_products = st.tabs(tab_names)
        for tab, product_name in zip(tab_products, tab_names):
            with tab:
                product_message = messages.get(product_name, "")
                if not product_message.strip():
                    st.info(f"No {product_name} message is available. Check that the required All Offices file(s) are uploaded.")
                else:
                    # st.code mirrors the NDC / DC report presentation and provides a direct copy control.
                    st.code(product_message, language=None, wrap_lines=True)
                    safe_name = product_name.lower().replace(" ", "_")
                    st.download_button(
                        f"Download {product_name} message (.txt)",
                        data=product_message,
                        file_name=f"HQ_Delivery_Transit_{safe_name}_Message.txt",
                        mime="text/plain",
                        key=f"hq_directorate_message_download_{safe_name}",
                    )


def page_text(st):
    sb = st.sidebar
    sb.divider()
    sb.header("Upload Report File")
    f = sb.file_uploader("Daily report Excel (with the 'Morning report' and '24 Morning report' sheets)",
                         type=["xlsx", "xlsm"], key="tx_file")
    sb.date_input("Report date (used only if the sheet has no date)", datetime.date.today(), key="tx_date")
    sb.divider()
    sb.header("Options")
    num = lambda label, v, key: sb.number_input(label, min_value=0.0, max_value=100.0, value=v, step=0.5,
                                                format="%.1f", key=key)
    opts = {}
    for kind, head, d in (("ndc", "NDCs", (95.0, 85.0, 5.0, 5.0)), ("dc", "DCs", (95.0, 85.0, 5.0, 15.0)),
                          ("24", "24 Speed Post (NDCs/DCs)", (85.0, 85.0, 5.0, 10.0))):
        sb.subheader(head)
        if kind == "24":                    # here the target in the text IS the mark: one box drives both lines
            mark = num("Successful delivery mark % (the Daily Target line and the list use this)", d[1], "tx_24_m")
            target = mark
        else:
            target = num("Daily target % (shown in the text)", d[0], f"tx_{kind}_t")
            mark = num("Successful delivery mark % (list offices below)", d[1], f"tx_{kind}_m")
        opts[kind] = (target, mark,
                      num("Redirection above %", d[2], f"tx_{kind}_r"),
                      num("Return above %", d[3], f"tx_{kind}_x"))
    st.title("Text for DC / NDC / 24 Reports")
    st.info("Upload the daily Excel. The texts are made from the **Morning report** sheet (NDCs and DCs) and the "
            "**24 Morning report** sheet. Set the successful delivery mark and the Redirection / Return limits "
            "in the sidebar, then use the copy button on each text.")
    if not f:
        return
    try:
        secs = read_text_workbook(f.getvalue())
    except Exception as e:
        st.error(f"Could not read the Excel file: {e}")
        return
    fallback, texts = st.session_state.get("tx_date", datetime.date.today()), []
    for kind, tab_name in (("ndc", "NDCs"), ("dc", "DCs"), ("24", "24 Speed Post")):
        if kind not in secs:
            st.warning(f"{tab_name}: table not found in the sheet - skipped.")
            continue
        try:
            texts.append((tab_name, make_text(kind, secs[kind], fallback, *opts[kind])))
        except Exception as e:
            st.warning(f"{tab_name}: {e}")
    if not texts:
        return
    st.download_button("Download all texts (.txt)", ("\n\n" + "-" * 30 + "\n\n").join(t for _, t in texts),
                       "DC_NDC_24_texts.txt", "text/plain")
    for tab, (_, text) in zip(st.tabs([n for n, _ in texts]), texts):
        try:
            tab.code(text, language=None, wrap_lines=True)
        except TypeError:
            tab.code(text, language=None)



def make_dss_performance_message(rows, report_date, target=100.0):
    """Create the requested Directorate-facing DSS usage message."""
    divisions = dss_aggregate(rows, "Division")
    division_values = []
    pdm_total = dss_total = 0.0
    for item in divisions.values():
        pdm, dss = item[2]
        usage = sd(dss, pdm) * 100
        division_values.append((item[0], usage))
        pdm_total += pdm
        dss_total += dss
    overall = sd(dss_total, pdm_total) * 100
    division_values.sort(key=lambda x: (-x[1], x[0].lower()))
    lines = [
        f"Delivery Mobile App Usage Report dated *{report_date}*",
        "",
        f"The target is - *{float(target):g}%*",
        f"Yesterday's performance - *{overall:.2f}%*",
        "",
        "Division wise %:",
    ]
    lines.extend(f"{name} : {usage:.2f}%" for name, usage in division_values)
    lines += [
        "",
        f"All the divisions are requested to make efforts to improve the Delivery Mobile App Usage to reach the target of {float(target):g}%",
    ]
    return "\n".join(lines), overall


def page_dss(st):
    sb = st.sidebar
    today = datetime.date.today()
    sb.divider()
    sb.header("Report Options")
    lv = sb.multiselect("Report level", list(LEVELS), default=["Division-wise"], key="dss_lv")
    sort_by = sb.selectbox("Sort by", DSS_SORT, key="dss_sort")
    order = sb.radio("Order", ORDERS, key="dss_order")
    hide_zero = sb.checkbox("Hide offices with no articles", value=True, key="dss_hide")
    target = sb.number_input("Target for Delivery Mobile App Usage (%)",
                             min_value=0.0, max_value=100.0, value=100.0,
                             step=0.5, key="dss_target")

    sb.divider()
    sb.header("Report date")
    report_date = sb.date_input("Date", today, key="dss_single_date")
    single_file = sb.file_uploader(
        "Excel/CSV file (Delivery Mobile App Usage export)",
        type=["csv", "xlsx"], key="dss_single_file"
    )
    previous_file = sb.file_uploader(
        "Previous day's file (optional, to show Previous day's % and Increase/decrease)",
        type=["csv", "xlsx"], key="dss_previous_file"
    )
    previous_date = sb.date_input(
        "Previous day's date", today - datetime.timedelta(days=1), key="dss_previous_date"
    )

    with sb.expander("Compare two dates (optional)", expanded=False):
        sb.caption("Upload both period files to create the existing comparison report.")
        ca, cb = sb.columns(2)
        date1 = ca.date_input("Period 1 date", today - datetime.timedelta(days=1), key="dss_a1")
        date2 = cb.date_input("Period 2 date", today, key="dss_a2")
        file1 = st.file_uploader("Period 1 file", type=["csv", "xlsx"], key="dss_f1")
        file2 = st.file_uploader("Period 2 file", type=["csv", "xlsx"], key="dss_f2")

    st.title("DSS App Report")
    st.info(
        "Upload one Delivery Mobile App Usage Excel/CSV file and select its date to generate "
        "a one-day DSS report. The report shows PDM article count, DSS article count and "
        "Mobile Usage = DSS article count / PDM article count. Optionally upload the previous "
        "day file to show Previous day's % and Increase/decrease. To compare two reporting "
        "periods, upload both files in the optional comparison section."
    )
    if not lv:
        st.warning("Select at least one report level in the sidebar.")
        return

    try:
        # Two-period comparison takes priority only when both comparison files are supplied.
        if file1 and file2:
            (r1, k1), (r2, k2) = read_dss(file1), read_dss(file2)
            message_rows = r2
            message_date = date2.strftime("%d.%m.%Y")
            lab1, lab2 = date1.strftime("%d.%m.%Y"), date2.strftime("%d.%m.%Y")
            data, previews, notes = make_dss_report(
                r1, k1, r2, k2, [LEVELS[k] for k in LEVELS if k in lv],
                lab1, lab2, hide_zero, sort_by, order == ORDERS[1]
            )
            download_name = "DSS_App_Comparison_Report.xlsx"
            download_label = "Download DSS App Comparison Report (Excel)"
        elif file1 or file2:
            st.warning("For a two-date comparison, upload both Period 1 and Period 2 files. "
                       "Otherwise use the single-day upload above.")
            return
        elif single_file:
            rows, rank = read_dss(single_file)
            prev_rows, prev_rank = (read_dss(previous_file) if previous_file else ([], None))
            message_rows = rows
            message_date = report_date.strftime("%d.%m.%Y")
            label = report_date.strftime("%d.%m.%Y")
            previous_label = previous_date.strftime("%d.%m.%Y")
            data, previews, notes = make_dss_single_report(
                rows, rank, [LEVELS[k] for k in LEVELS if k in lv],
                label, hide_zero, sort_by, order == ORDERS[1],
                previous_rows=prev_rows, previous_rank=prev_rank,
                previous_label=previous_label
            )
            download_name = "DSS_App_One_Day_Report.xlsx"
            download_label = "Download One-Day DSS App Report (Excel)"
        else:
            return
    except Exception as e:
        st.error(f"Could not make the report: {e}")
        return

    for note in notes:
        st.warning(note)
    st.download_button(download_label, data, download_name, XLSX, type="primary")
    for tab, df in zip(st.tabs([f"{k}-wise" for k in previews]), previews.values()):
        fmt = {
            c: ("{:.2%}" if ("Usage" in c or "Difference" in c or "Previous day's %" in c
                              or c == "Increase/decrease") else "{:,.0f}")
            for c in df.columns if c != df.columns[0]
        }
        sty = df.style.format({c: f for c, f in fmt.items() if c in df.columns})
        mapper = getattr(sty, "map", None) or sty.applymap
        current_cols = [c for c in df.columns if c.endswith("% of Mobile Usage")]
        change_cols = [c for c in df.columns if c == "Increase/decrease"]
        if current_cols:
            sty = mapper(
                lambda v: "background-color: #F4CCCC; color: #C00000"
                if pd.notna(v) and v < 0.95 else "",
                subset=current_cols
            )
        if change_cols:
            sty = mapper(
                lambda v: ("background-color: #F4CCCC; color: #C00000"
                           if pd.notna(v) and v < -1e-9
                           else "background-color: #C6EFCE; color: #008000"
                           if pd.notna(v) and v > 1e-9 else ""),
                subset=change_cols
            )
        df_show(tab, sty)

    message, overall_usage = make_dss_performance_message(message_rows, message_date, target)
    st.subheader("Delivery Mobile App Usage – Directorate Message")
    st.caption(f"Overall Mobile App Usage: {overall_usage:.2f}% | Target: {target:g}%")
    st.text_area("Copy this performance message", value=message, height=300,
                 key="dss_performance_message")


def page_cod(st):
    sb = st.sidebar
    today = datetime.date.today()
    sb.divider()
    sb.header("Report Options")
    lv = sb.multiselect("Report level", list(LEVELS), default=["Division-wise"], key="cod_lv")
    sort_by = sb.selectbox("Sort by (latest period)", COD_SORT, key="cod_sort")
    order = sb.radio("Order", ORDERS, index=ORDERS.index("Descending (high to low)"), key="cod_order")
    target = sb.number_input("Target set by Directorate (%)", min_value=0.0, max_value=100.0,
                             value=95.0, step=0.5, key="cod_directorate_target")
    files, dates = {}, {}
    for k, d_from, d_to in ((1, today - datetime.timedelta(days=14), today - datetime.timedelta(days=8)),
                            (2, today - datetime.timedelta(days=7), today - datetime.timedelta(days=1))):
        sb.divider()
        sb.header(f"Period {k}" + (" (optional)" if k == 2 else ""))
        ca, cb = sb.columns(2)
        dates[k] = (ca.date_input("Delivery date from", d_from, key=f"cod_a{k}"),
                    cb.date_input("Delivery date to", d_to, key=f"cod_b{k}"))
        files[k] = sb.file_uploader(f"Period {k} file (COD Collection export)", type=["csv", "xlsx"], key=f"cod_f{k}")
    st.title("COD Collection Report")
    st.info("Upload the COD Collection Performance export of one period for its report, or both periods "
            "for Period 1, Period 2 and comparison. Select Office-wise to get separate division-heading "
            "sheets with the offices and their digital transaction performance.")
    if not lv:
        st.warning("Select at least one report level in the sidebar.")
        return
    if not (files[1] or files[2]):
        return
    try:
        txt = lambda k: range_text(dates[k][0], dates[k][1])
        ps = []
        parsed = {}
        for k in (1, 2):
            if files[k]:
                rows, rank = read_cod(files[k])
                parsed[k] = rows
                ps.append((rows, rank, txt(k)))
            else:
                ps.append(None)
        data, previews, notes = make_cod_report(ps[0], ps[1], [LEVELS[k] for k in LEVELS if k in lv], sort_by,
                                                order == ORDERS[1])
    except Exception as e:
        st.error(f"Could not make the report: {e}")
        return
    for note in notes:
        st.warning(note)
    st.download_button("Download COD Collection Report (Excel)", data, "COD_Collection_Report.xlsx", XLSX,
                       type="primary")
    if len(previews) > 3:
        pick = st.selectbox("Preview sheet", list(previews))
        views = [(st.container(), previews[pick])]
    else:
        views = list(zip(st.tabs(list(previews)), previews.values()))
    for holder, (title, df) in views:
        holder.subheader(title)
        fmt = {c: "{:.2f}" if ("%" in c or c.endswith("Difference")) else "{:,.0f}" for c in df.columns
               if any(h in c for h in COD_HEADS) or c == "Difference" or "Difference (" in c}
        df_show(holder, df.style.format(fmt, na_rep=""))

    # The WhatsApp text is based on the latest uploaded period (Period 2 if supplied).
    latest = 2 if 2 in parsed else 1
    text_date = txt(latest)
    message = make_cod_directorate_text(parsed[latest], text_date, target)
    st.subheader("Directorate Target – WhatsApp Message")
    st.caption(f"Target: {target:g}% | Message uses {text_date} data.")
    st.text_area("Copy this performance message", value=message, height=320, key="cod_whatsapp_message")


def page_2448(st):
    sb = st.sidebar
    today = datetime.date.today()
    last_prev = today.replace(day=1) - datetime.timedelta(days=1)
    sb.divider()
    sb.header("Report Options")
    lv = sb.multiselect("Report level", list(DD_LEVELS), default=["Sub Division Level"], key="dd24_lv")
    otypes = sb.multiselect("Office type", OFFICE_TYPES, default=["All Offices"], key="dd24_ot")
    base = sb.radio("Percentages based on", ["Received", "Invoiced", "Both (two sets of sheets)"], key="dd24_base")
    sort_by = sb.selectbox("Sort by", list(SORT_OPTIONS), list(SORT_OPTIONS).index("D+0 Delivered %"), key="dd24_sort")
    order = sb.radio("Order", ORDERS, index=1, key="dd24_order")
    sort_on = sb.radio("Sort using (when comparing)", ["Earlier period", "Later period", "Comparison"], index=1,
                       key="dd24_on")
    dates, files = {}, {}
    for k, d_from, d_to, head in ((1, last_prev.replace(day=1), last_prev, "Period 1"),
                                  (2, today.replace(day=1), today, "Period 2 (optional)")):
        sb.divider()
        sb.header(head)
        ca, cb = sb.columns(2)
        dates[k] = (ca.date_input("From", d_from, key=f"dd24_a{k}"), cb.date_input("To", d_to, key=f"dd24_b{k}"))
        files[k] = dd_uploaders(sb, f"dd24f{k}", f"Period {k} files", expanded=(k == 1))
    st.title("24/48 Reports")
    st.info("Upload the **Delivery Transit Analysis (D-9)** export of each product type: DDD Letter (24 / 48 Speed Post "
            "Document) and DDD Parcel (24 / 24 Special / 48 Speed Post Parcel). Period 1 alone gives its D+0 report; "
            "add Period 2 to get both reports and their comparison. Use **Office type** to keep only some offices "
            "(needs Office Level files). Comparison = Period 2 minus Period 1 (green = better).")
    if not lv:
        st.warning("Select at least one report level in the sidebar.")
        return
    types = None if (not otypes or "All Offices" in otypes) else set(otypes)
    try:
        P = {k: dd_read_period(st, files[k], f"Period {k}", types) for k in (1, 2)}
    except Exception as e:
        st.error(f"Could not read the files: {e}")
        return
    if not any(P.values()):
        return
    bases = {"Received": [True], "Invoiced": [False]}.get(base, [True, False])
    try:
        data, previews, notes = make_2448_workbook(P, dates, [DD_LEVELS[k] for k in DD_LEVELS if k in lv], bases,
                                                   SORT_OPTIONS[sort_by], order == ORDERS[1],
                                                   ["Earlier period", "Later period", "Comparison"].index(sort_on))
    except Exception as e:
        st.error(f"Could not make the report: {e}")
        return
    for n in notes:
        st.warning(n)
    st.download_button("Download 24/48 Reports (Excel)", data, "24_48_Reports.xlsx", XLSX, type="primary")
    st.caption(f"{len(previews)} sheets in the Excel.")
    if len(previews) > 6:
        pick = st.selectbox("Preview sheet", list(previews))
        views = [(st.container(), previews[pick])]
    else:
        views = list(zip(st.tabs(list(previews)), previews.values()))
    for holder, blocks in views:
        for title, df, fm in blocks:
            holder.subheader(title)
            fmt = {c: FMT_PY[f] for c, f in zip(df.columns, fm) if f}
            df_show(holder, df.style.format(fmt))


def page_region(st):
    sb = st.sidebar
    today = datetime.date.today()
    last_prev = today.replace(day=1) - datetime.timedelta(days=1)
    sb.divider()
    dates = {}
    for k, head, cap, d_from, d_to in [
            (1, "Period 1", "The base period. Period 2 (+ Period 3) is compared with it.", last_prev.replace(day=1), last_prev),
            (2, "Period 2", "", today.replace(day=1), today),
            (3, "Period 3 (optional)", "If given, Period 2 + Period 3 are added together and compared with Period 1.", today, today)]:
        sb.header(head)
        if cap:
            sb.caption(cap)
        ca, cb = sb.columns(2)
        dates[k] = (ca.date_input("From", d_from, key=f"rg_a{k}"), cb.date_input("To", d_to, key=f"rg_b{k}"))
    sb.divider()
    sb.header("Report Options")
    base = sb.radio("Percentages based on", ["Received", "Invoiced", "Both (two sets of sheets)"], key="rg_base")
    sort_by = sb.selectbox("Sort by", list(SORT_OPTIONS), list(SORT_OPTIONS).index(SORT_DEFAULT), key="rg_sort")
    order = sb.radio("Order", ORDERS, key="rg_order")
    sort_on = sb.radio("Sort using (when comparing)", ["Earlier period", "Later period", "Comparison"], index=1,
                       key="rg_on")
    sb.divider()
    sb.header("Upload Report Files")
    sb.caption("Upload the Region level raw files of each period (All Offices file, and optionally the BOs file).")
    files = {1: hq_uploaders(sb, "rg1", "Period 1 files", True),
             2: hq_uploaders(sb, "rg2", "Period 2 files"),
             3: hq_uploaders(sb, "rg3", "Period 3 files (optional)")}

    st.title("Region wise Delivery Transit Analysis (D+0)")
    st.info("Upload the raw files of **Period 1** from the sidebar to get the Region wise D+0 report. Add **Period 2** "
            "and it is compared with Period 1. Add **Period 3** as well and Period 2 + Period 3 are added together, "
            "and that total is compared with Period 1. If you leave **Period 1** empty you still get Period 2, "
            "Period 3, their comparison and their sum (Period 2 + Period 3). For All Products, Speed Letter and "
            "Parcels, with BOs and Excluding-BOs tables when a BOs file is given. Comparison columns show later "
            "minus earlier (green = better, red = worse for the % columns).")
    try:
        P = {k: region_read_period(st, files[k], f"Period {k}") for k in (1, 2, 3)}
    except Exception as e:
        st.error(f"Could not read the files: {e}")
        return
    if not any(P.values()):
        return
    bases = {"Received": [True], "Invoiced": [False]}.get(base, [True, False])
    try:
        data, previews, notes = make_hq_workbook(P, dates, ["Division"], bases, SORT_OPTIONS[sort_by],
                                                 order == ORDERS[1],
                                                 ["Earlier period", "Later period", "Comparison"].index(sort_on))
    except Exception as e:
        st.error(f"Could not make the report: {e}")
        return
    for n in notes:
        st.warning(n)
    multi = sum(1 for k in P if P[k]) > 1
    st.download_button("Download Region wise D+0 Reports (Master Excel Workbook)", data,
                       "Region_D0_Multi_Period_Reports.xlsx" if multi else "Region_D0_Reports.xlsx", XLSX,
                       type="primary")
    st.caption(f"{len(previews)} sheets in the Excel.")
    if len(previews) > 6:
        pick = st.selectbox("Preview sheet", list(previews))
        views = [(st.container(), previews[pick])]
    else:
        views = list(zip(st.tabs(list(previews)), previews.values()))
    for holder, blocks in views:
        for title, df, fm in blocks:
            holder.subheader(title)
            fmt = {c: FMT_PY[f] for c, f in zip(df.columns, fm) if f}
            df_show(holder, df.style.format(fmt))


def nd_uploaders(sb, prefix, label, expanded=False):
    ex = sb.expander(label, expanded=expanded)
    return {slot: ex.file_uploader(lab, type=["csv", "xlsx"], key=f"{prefix}_{slot}") for slot, lab in ND_FILES}


def page_nd(st):
    sb = st.sidebar
    today = datetime.date.today()
    sb.divider()
    dates = {}
    for k, head, cap in ((1, "Period 1", "The base period. Period 2 (+ Period 3) is compared with it."),
                         (2, "Period 2", ""),
                         (3, "Period 3 (optional)", "If given, Period 2 + Period 3 are added together and compared "
                                                    "with Period 1.")):
        sb.header(head)
        if cap:
            sb.caption(cap)
        d = today - datetime.timedelta(days=3 - k)
        ca, cb = sb.columns(2)
        dates[k] = (ca.date_input("From", d, key=f"nd_a{k}"), cb.date_input("To", d, key=f"nd_b{k}"))
    sb.caption("A period with the same From and To date is shown as that single date.")
    sb.divider()
    sb.header("Report Options")
    sb.caption("Choose an independent row-sorting method for each report group.")
    sort = {
        "NDCs": sb.selectbox("NDCs sorting", ND_SORTS, index=ND_SORTS.index(ND_SORT_DEFAULTS["NDCs"]),
                             key="nd_sort_ndcs"),
        "DCs": sb.selectbox("DCs sorting", ND_SORTS, index=ND_SORTS.index(ND_SORT_DEFAULTS["DCs"]),
                             key="nd_sort_dcs"),
        "NDC DC": sb.selectbox("NDC DC (All Products) sorting", ND_SORTS,
                                index=ND_SORTS.index(ND_SORT_DEFAULTS["NDC DC"]),
                                key="nd_sort_ndc_dc"),
        "24": sb.selectbox("24 NDCs / DCs sorting", ND_SORTS, index=ND_SORTS.index(ND_SORT_DEFAULTS["24"]),
                            key="nd_sort_24")
    }
    tx = sb.expander("Text options")
    opts = {}
    for kind, head in (("ndc", "NDCs"), ("dc", "DCs"), ("24", "24 Speed Post (NDCs/DCs)")):
        t0, m0, r0, x0 = ND_TEXT_DEFAULTS[kind]
        tx.subheader(head)
        num = lambda label, v, key: tx.number_input(label, min_value=0.0, max_value=100.0, value=v, step=0.5,
                                                    format="%.1f", key=key)
        if kind == "24":
            mark = num("Successful delivery mark % (also the Daily Target line)", m0, "nd_tx_24_m")
            target = mark
        else:
            target = num("Daily target % (shown in the text)", t0, f"nd_tx_{kind}_t")
            mark = num("Successful delivery mark % (list offices below)", m0, f"nd_tx_{kind}_m")
        opts[kind] = (target, mark, num("Redirection above %", r0, f"nd_tx_{kind}_r"),
                      num("Return above %", x0, f"nd_tx_{kind}_x"))
    sb.divider()
    sb.header("Upload Raw Files")
    sb.caption("Per period: the NDC and DC files of All Products and of the 24 Speed Post product.")
    files = {1: nd_uploaders(sb, "nd1", "Period 1 files", True),
             2: nd_uploaders(sb, "nd2", "Period 2 files"),
             3: nd_uploaders(sb, "nd3", "Period 3 files (optional)")}

    st.title("NDC / DC D+0 Reports")
    st.info("Upload the raw files of **Period 1** to get the Brief and Detailed Excel. Handling Capacity is added "
            "to every office-wise report and totalled. Edit the manpower strength below whenever it changes; "
            "capacity is recalculated automatically. The separate Handling Capacity Excel contains the current "
            "DC and NDC strength and calculated capacity.")

    # Editable manpower strength; initial values are taken from the supplied Manpower.xlsx.
    with st.expander("Edit Handling Capacity / Manpower", expanded=False):
        st.caption("Edit the three manpower counts. Capacity rates: DC = 70 / 90 / 60; NDC = 70 / 55 / 35 "
                   "articles per 4-wheeler / 2-wheeler / GDS respectively. Add rows for new offices if required.")
        dc_default = pd.DataFrame(ND_DEFAULT_DC_STRENGTH, columns=ND_STRENGTH_COLUMNS)
        ndc_default = pd.DataFrame(ND_DEFAULT_NDC_STRENGTH, columns=ND_STRENGTH_COLUMNS)
        dc_seed = st.session_state.get("nd_dc_strength_seed", dc_default)
        ndc_seed = st.session_state.get("nd_ndc_strength_seed", ndc_default)
        dc_edit = st.data_editor(dc_seed, key="nd_dc_strength_editor", num_rows="dynamic", hide_index=True,
                                 column_config={c: st.column_config.NumberColumn(c, min_value=0, step=1)
                                                for c in ND_STRENGTH_COLUMNS[1:]},
                                 use_container_width=True)
        ndc_edit = st.data_editor(ndc_seed, key="nd_ndc_strength_editor", num_rows="dynamic", hide_index=True,
                                  column_config={c: st.column_config.NumberColumn(c, min_value=0, step=1)
                                                 for c in ND_STRENGTH_COLUMNS[1:]},
                                  use_container_width=True)
        st.session_state["nd_dc_strength_seed"] = dc_edit.copy()
        st.session_state["nd_ndc_strength_seed"] = ndc_edit.copy()
    capacity_map, capacity_tables = nd_capacity_tables(dc_edit, ndc_edit)
    capacity_xlsx = nd_handling_capacity_workbook(capacity_tables)
    st.download_button("Download Handling Capacity Excel", capacity_xlsx, "NDC_DC_Handling_Capacity.xlsx", XLSX)
    cap_cols = st.columns(2)
    for col, kind, label in ((cap_cols[0], "DC", "DC"), (cap_cols[1], "NDC", "NDC")):
        dfc = capacity_tables[kind]
        col.metric(f"{label} total handling capacity", f"{int(dfc['Handling Capacity'].sum()):,}")

    try:
        A = {k: nd_read_period(st, files[k], f"Period {k}") for k in (1, 2, 3)}
    except Exception as e:
        st.error(f"Could not read the files: {e}")
        return
    if not any(A.values()):
        return
    try:
        brief, pv_b, notes = nd_workbook(A, dates, False, sort, capacity_map)
        detailed, pv_d, _ = nd_workbook(A, dates, True, sort, capacity_map)
    except Exception as e:
        st.error(f"Could not make the reports: {e}")
        return
    for n in notes:
        st.warning(n)
    c1, c2 = st.columns(2)
    c1.download_button("Download Brief Excel", brief, "NDC_DC_D0_Reports_Brief.xlsx", XLSX, type="primary")
    c2.download_button("Download Detailed Excel", detailed, "NDC_DC_D0_Reports_Detailed.xlsx", XLSX, type="primary")
    st.caption(f"{len(pv_b)} sheets in each Excel.")

    tper = nd_text_periods(A, dates)
    if tper:
        st.subheader("Texts")
        labels = list(tper)
        default = "Period 3" if "Period 3" in tper else "Period 2" if "Period 2" in tper else "Period 1"
        pick_t = st.selectbox("Texts for", labels, index=labels.index(default), key="nd_tx_per")
        texts = nd_texts(tper[pick_t][0], tper[pick_t][1], opts)
        for name, t in texts:
            if t is None:
                st.warning(f"{name}: no text - the files for it are missing in this period.")
        shown = [(n, t) for n, t in texts if t]
        if shown:
            st.download_button("Download all texts (.txt)", ("\n\n" + "-" * 30 + "\n\n").join(t for _, t in shown),
                               "NDC_DC_24_texts.txt", "text/plain")
            for tab, (_, t) in zip(st.tabs([n for n, _ in shown]), shown):
                try:
                    tab.code(t, language=None, wrap_lines=True)
                except TypeError:
                    tab.code(t, language=None)

    st.subheader("Preview")
    which = st.radio("Show", ["Brief", "Detailed"], horizontal=True, key="nd_prev")
    pv = pv_b if which == "Brief" else pv_d
    pick = st.selectbox("Sheet", list(pv), key="nd_prev_sheet")
    title, df, fm = pv[pick]
    st.caption(title)
    fmt = {c: FMT_PY[f] for c, f in zip(df.columns, fm) if f}
    df_show(st, df.style.format(fmt))


def page_compare(st):
    st.title("Delivery Transit Analysis (D+0) - Period Comparison")
    st.info("Upload the two report Excel files you want to compare (reports made by this app, or the "
            "master workbooks). The comparison is built for every sheet that exists in both files.")
    c1, c2 = st.columns(2)
    f1 = c1.file_uploader("1) Earlier period report", type=["xlsx", "xlsm"])
    f2 = c2.file_uploader("2) Later period report", type=["xlsx", "xlsm"])
    if not (f1 and f2):
        return
    try:
        data, previews, notes = run_comparison(f1.getvalue(), f2.getvalue())
    except Exception as e:
        st.error(f"Could not compare these files: {e}")
        return
    for n in notes:
        st.warning(n)
    st.download_button("Download comparison Excel", data, "Comparison_Report.xlsx", XLSX, type="primary")
    fmt = {COMP_HEAD[0]: "{:+,.0f}", **{c: "{:+.2%}" for c in COMP_HEAD[1:]}}
    for tab, blocks in zip(st.tabs(list(previews)), previews.values()):
        for title, df in blocks:
            tab.subheader(title)
            df_show(tab, df.style.format(fmt))



# ---------- Reasons for Return Consolidation ----------
RRC_I_HEAD = [
    "Date", "Office / Unit", "Name of identified office", "Articles received",
    "Articles delivered", "Articles returned", "Return %", "Major reason for returns",
    "Lapses noticed (Yes/ No)", "Corrective action taken"
]
RRC_II_HEAD = [
    "Date", "Office / Unit", "Name of bulk customer", "Customer ID / Account No.",
    "Articles received", "Articles delivered", "Articles returned", "Return %",
    "Major reasons for returns", "Action taken / Remarks"
]
RRC_III_HEAD = [
    "Date", "Office / Unit", "Article Number", "Name of customer / Addressee",
    "Mobile Number", "Reason for return as per system", "Whether contacted (Yes/No)",
    "Customer's feedback / Actual reason for non-delivery",
    "Action taken / Further follow-up required"
]


def rrc_clean(v):
    if v is None:
        return ""
    if isinstance(v, str):
        return " ".join(v.split())
    return v


def rrc_norm(v):
    return re.sub(r"[^a-z0-9]+", "", str(v or "").lower())


def rrc_date(sheet_name, rows):
    m = re.search(r"(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4})", str(sheet_name))
    if not m:
        for row in rows[:5]:
            for v in row:
                m = re.search(r"(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4})", str(v or ""))
                if m:
                    break
            if m:
                break
    if m:
        try:
            return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))).strftime("%d.%m.%Y")
        except ValueError:
            pass
    return str(sheet_name)


def rrc_section_number(row):
    text = " ".join(str(v) for v in row if v is not None).lower()
    m = re.search(r"annexure\s*[-–]?\s*(iii|ii|i|3|2|1)\b", text)
    if not m:
        return None
    return {"i": 1, "1": 1, "ii": 2, "2": 2, "iii": 3, "3": 3}[m.group(1)]


def rrc_header_kind(row):
    cells = [rrc_norm(v) for v in row]
    joined = "|".join(cells)
    if "nameofidentifiedoffice" in joined and "articlesreceived" in joined:
        return 1
    if "nameofbulkcustomer" in joined and "articlesreceived" in joined:
        return 2
    if "articlenumber" in joined and ("reasonforreturnasper system".replace(" ", "") in joined or "whethercontacted" in joined):
        return 3
    return None


def rrc_find_col(headers, *needles, default=None):
    for i, h in enumerate(headers):
        nh = rrc_norm(h)
        if all(n in nh for n in needles):
            return i
    return default


def rrc_find_exact(headers, expected, default=None):
    expected = {rrc_norm(x) for x in expected}
    for i, h in enumerate(headers):
        if rrc_norm(h) in expected:
            return i
    return default


def rrc_val(row, idx):
    return row[idx] if idx is not None and idx < len(row) else None


def rrc_parse_file(file_name, file_bytes):
    """Read every date-named sheet and extract Annexures I, II and III."""
    bio = io.BytesIO(file_bytes)
    wb_values = load_workbook(bio, data_only=True, read_only=False)
    wb_formulas = load_workbook(io.BytesIO(file_bytes), data_only=False, read_only=False)
    out = {1: [], 2: [], 3: []}
    notes = []
    for ws in wb_values.worksheets:
        if ws.sheet_state != "visible":
            continue
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        date_text = rrc_date(ws.title, rows)
        formula_ws = wb_formulas[ws.title]
        sheet_starts = {1: len(out[1]), 2: len(out[2]), 3: len(out[3])}
        sections = []
        for ri, row in enumerate(rows):
            sec = rrc_section_number(row)
            if sec:
                sections.append((ri, sec))
        # Also support files where the annexure title is absent but the header row is present.
        for ri, row in enumerate(rows):
            kind = rrc_header_kind(row)
            if kind and not any(s == kind and start < ri for start, s in sections):
                sections.append((ri - 1, kind))
        sections.sort()
        for pos, (start, kind) in enumerate(sections):
            # Locate the actual header row after the annexure label.
            header_ri = None
            for j in range(max(0, start), min(len(rows), start + 5)):
                if rrc_header_kind(rows[j]) == kind:
                    header_ri = j
                    break
            if header_ri is None:
                continue
            headers = rows[header_ri]
            next_start = sections[pos + 1][0] if pos + 1 < len(sections) else len(rows)
            for ri in range(header_ri + 1, next_start):
                row = rows[ri]
                if not any(v is not None and str(v).strip() for v in row):
                    continue
                # Ignore spacer / serial-only rows.
                if kind == 1:
                    office_idx = rrc_find_col(headers, "name", "identified", "office", default=1)
                    office_name = rrc_val(row, office_idx)
                    if not office_name:
                        continue
                    recv_i = rrc_find_col(headers, "articles", "received", default=2)
                    del_i = rrc_find_col(headers, "articles", "delivered", default=3)
                    ret_i = rrc_find_col(headers, "articles", "returned", default=4)
                    pct_i = rrc_find_exact(headers, ["Return %", "Return percentage"], default=5)
                    reason_i = rrc_find_col(headers, "major", "reason", default=6)
                    lapse_i = rrc_find_col(headers, "lapses", default=7)
                    action_i = rrc_find_col(headers, "corrective", default=8)
                    recv, delivered = rrc_val(row, recv_i), rrc_val(row, del_i)
                    returned, pct = rrc_val(row, ret_i), rrc_val(row, pct_i)
                    # Formula cells without cached values are reconstructed from the counts.
                    recv_n, del_n = to_num(recv), to_num(delivered)
                    ret_n = to_num(returned)
                    if returned is None and recv is not None and delivered is not None:
                        ret_n = max(0, recv_n - del_n)
                        returned = ret_n
                    if delivered is None and recv is not None and returned is not None:
                        del_n = max(0, recv_n - ret_n)
                        delivered = del_n
                    if pct is None and recv_n:
                        pct = ret_n * 100 / recv_n
                    out[1].append([
                        date_text, str(file_name).rsplit(".", 1)[0], rrc_clean(office_name),
                        recv_n, del_n, ret_n, to_num(pct),
                        rrc_clean(rrc_val(row, reason_i)), rrc_clean(rrc_val(row, lapse_i)),
                        rrc_clean(rrc_val(row, action_i))
                    ])
                elif kind == 2:
                    name_i = rrc_find_col(headers, "name", "bulk", "customer", default=1)
                    name = rrc_val(row, name_i)
                    if not name:
                        continue
                    id_i = rrc_find_col(headers, "customer", "id", default=2)
                    recv_i = rrc_find_col(headers, "articles", "received", default=3)
                    del_i = rrc_find_col(headers, "articles", "delivered", default=4)
                    ret_i = rrc_find_col(headers, "articles", "returned", default=5)
                    pct_i = rrc_find_exact(headers, ["Return %", "Return percentage"], default=6)
                    reason_i = rrc_find_col(headers, "major", "reason", default=7)
                    action_i = rrc_find_col(headers, "action", default=8)
                    recv, delivered = rrc_val(row, recv_i), rrc_val(row, del_i)
                    returned, pct = rrc_val(row, ret_i), rrc_val(row, pct_i)
                    recv_n, del_n = to_num(recv), to_num(delivered)
                    ret_n = to_num(returned)
                    if returned is None and recv is not None and delivered is not None:
                        ret_n = max(0, recv_n - del_n)
                    if delivered is None and recv is not None and returned is not None:
                        del_n = max(0, recv_n - ret_n)
                    if pct is None and recv_n:
                        pct = ret_n * 100 / recv_n
                    out[2].append([
                        date_text, str(file_name).rsplit(".", 1)[0], rrc_clean(name),
                        rrc_clean(rrc_val(row, id_i)), recv_n, del_n, ret_n, to_num(pct),
                        rrc_clean(rrc_val(row, reason_i)), rrc_clean(rrc_val(row, action_i))
                    ])
                else:
                    article_i = rrc_find_col(headers, "article", "number", default=1)
                    article = rrc_val(row, article_i)
                    if not article:
                        continue
                    name_i = rrc_find_col(headers, "name", "customer", default=2)
                    mobile_i = rrc_find_col(headers, "mobile", default=3)
                    sys_i = rrc_find_col(headers, "reason", "return", default=4)
                    contact_i = rrc_find_col(headers, "contacted", default=5)
                    feedback_i = rrc_find_col(headers, "feedback", default=6)
                    action_i = rrc_find_col(headers, "action", default=7)
                    out[3].append([
                        date_text, str(file_name).rsplit(".", 1)[0], str(article).strip(),
                        rrc_clean(rrc_val(row, name_i)), rrc_clean(rrc_val(row, mobile_i)),
                        rrc_clean(rrc_val(row, sys_i)), rrc_clean(rrc_val(row, contact_i)),
                        rrc_clean(rrc_val(row, feedback_i)), rrc_clean(rrc_val(row, action_i))
                    ])
        identified = []
        for item in out[1][sheet_starts[1]:]:
            office = str(item[2]).strip()
            if office and office not in identified:
                identified.append(office)
        office_label = identified[0] if len(identified) == 1 else str(file_name).rsplit(".", 1)[0]
        for k in (1, 2, 3):
            for item in out[k][sheet_starts[k]:]:
                item[1] = office_label
        if date_text == str(ws.title) and not re.search(r"\d{1,2}[.\-/]\d{1,2}[.\-/]\d{4}", str(ws.title)):
            notes.append(f"{file_name} / {ws.title}: date could not be identified; sheet name used.")
    wb_values.close()
    wb_formulas.close()
    if not any(out.values()):
        raise ValueError(f"{file_name}: no Annexure I, II or III tables were recognized.")
    return out, notes


def rrc_total_row(kind, data, headers):
    """Build a bold total row for each annexure without summing percentages."""
    total = [""] * len(headers)
    if kind == 1:
        total[2] = "TOTAL"
        for idx in (3, 4, 5):
            total[idx] = sum(to_num(row[idx]) for row in data)
        total[6] = (total[5] * 100 / total[3]) if total[3] else 0
    elif kind == 2:
        total[2] = "TOTAL"
        for idx in (4, 5, 6):
            total[idx] = sum(to_num(row[idx]) for row in data)
        total[7] = (total[6] * 100 / total[4]) if total[4] else 0
    else:
        total[0] = "TOTAL ARTICLES"
        total[2] = len(data)
    return total


def rrc_style_sheet(ws, title, headers, data, widths=None, percent_cols=(), total_kind=None):
    ws.sheet_view.showGridLines = False
    ncols = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, title)
    c.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="1F4E78")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26
    for j, h in enumerate(headers, 1):
        c = ws.cell(2, j, h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    for ri, row in enumerate(data, 3):
        for ci, value in enumerate(row, 1):
            c = ws.cell(ri, ci, value)
            c.border = BOX
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if ri % 2:
                c.fill = PatternFill("solid", fgColor="EAF2F8")
            if ci - 1 in percent_cols:
                c.number_format = '0.00"%"'
    if total_kind is not None:
        total = rrc_total_row(total_kind, data, headers)
        total_ri = len(data) + 3
        for ci, value in enumerate(total, 1):
            c = ws.cell(total_ri, ci, value)
            c.font = Font(name="Calibri", bold=True)
            c.fill = PatternFill("solid", fgColor="D9EAF7")
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if ci - 1 in percent_cols:
                c.number_format = '0.00"%"'
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{L(ncols)}{max(2, len(data)+2)}"
    for i, h in enumerate(headers, 1):
        ws.column_dimensions[L(i)].width = (widths or {}).get(i, min(max(len(str(h)) + 3, 15), 34))
    ws.row_dimensions[2].height = 42


def rrc_reason_summary(rows, column_index):
    from collections import Counter
    counts = Counter()
    for row in rows:
        val = str(row[column_index] or "").strip()
        if not val:
            val = "Not recorded"
        counts[val] += 1
    total = sum(counts.values())
    return [[reason, count, (count / total * 100 if total else 0)] for reason, count in
            sorted(counts.items(), key=lambda x: (-x[1], x[0].lower()))]


def rrc_make_workbook(data_by_kind):
    wb = Workbook()
    wb.remove(wb.active)
    all_i, all_ii, all_iii = (data_by_kind[k] for k in (1, 2, 3))
    # Date-sort rows while retaining original detail order within each date.
    def date_key(row):
        try:
            return datetime.datetime.strptime(str(row[0]), "%d.%m.%Y")
        except Exception:
            return datetime.datetime.max
    all_i.sort(key=date_key)
    all_ii.sort(key=date_key)
    all_iii.sort(key=date_key)

    rrc_style_sheet(wb.create_sheet("Annexure I Master"), "MASTER CONSOLIDATION - ANNEXURE I",
                    RRC_I_HEAD, all_i, {1: 14, 2: 34, 3: 30, 4: 17, 5: 17, 6: 17, 7: 14, 8: 42, 9: 22, 10: 36}, (6,), 1)
    rrc_style_sheet(wb.create_sheet("Annexure II Master"), "MASTER CONSOLIDATION - ANNEXURE II",
                    RRC_II_HEAD, all_ii, {1: 14, 2: 34, 3: 26, 4: 24, 5: 17, 6: 17, 7: 17, 8: 14, 9: 42, 10: 36}, (7,), 2)
    rrc_style_sheet(wb.create_sheet("Annexure III Master"), "MASTER CONSOLIDATION - ANNEXURE III",
                    RRC_III_HEAD, all_iii, {1: 14, 2: 34, 3: 20, 4: 48, 5: 22, 6: 28, 7: 24, 8: 48, 9: 42}, total_kind=3)

    # Combined master sheet, with all three annexures stacked just like the supplied sample.
    ws = wb.create_sheet("Master data of all sheets")
    ws.sheet_view.showGridLines = False
    r = 1
    for label, heads, rows in [
        ("ANNEXURE I - OFFICE-WISE DAILY CONSOLIDATION", RRC_I_HEAD, all_i),
        ("ANNEXURE II - BULK CUSTOMER CONSOLIDATION", RRC_II_HEAD, all_ii),
        ("ANNEXURE III - ARTICLE-WISE RETURN DETAILS", RRC_III_HEAD, all_iii),
    ]:
        n = len(heads)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n)
        c = ws.cell(r, 1, label)
        c.font = Font(bold=True, color="FFFFFF", size=12)
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center")
        r += 1
        for j, h in enumerate(heads, 1):
            c = ws.cell(r, j, h)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="4472C4")
            c.border = BOX
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        r += 1
        for row in rows:
            for j, v in enumerate(row, 1):
                c = ws.cell(r, j, v)
                c.border = BOX
                c.alignment = Alignment(vertical="top", wrap_text=True)
                if r % 2:
                    c.fill = PatternFill("solid", fgColor="EAF2F8")
            r += 1
        kind = 1 if heads is RRC_I_HEAD else (2 if heads is RRC_II_HEAD else 3)
        total = rrc_total_row(kind, rows, heads)
        for j, v in enumerate(total, 1):
            c = ws.cell(r, j, v)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="D9EAF7")
            c.border = BOX
        r += 3
    for j in range(1, max(len(RRC_I_HEAD), len(RRC_II_HEAD), len(RRC_III_HEAD)) + 1):
        ws.column_dimensions[L(j)].width = 24 if j not in (1, 3, 4, 8, 9, 10) else 38
    ws.freeze_panes = "A3"

    # Summary: system reason and actual feedback are separately counted.
    summary = wb.create_sheet("Return Reasons Summary")
    summary.sheet_view.showGridLines = False
    summary.merge_cells("A1:C1")
    summary["A1"] = "REASONS FOR RETURN - CONSOLIDATED SUMMARY"
    summary["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    summary["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    summary["A1"].alignment = Alignment(horizontal="center")
    sections = [
        ("Reason for return as per system", rrc_reason_summary(all_iii, 5)),
        ("Customer feedback / actual reason for non-delivery", rrc_reason_summary(all_iii, 7)),
    ]
    rr = 3
    for heading, rows in sections:
        summary.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
        summary.cell(rr, 1, heading).font = Font(bold=True, color="FFFFFF")
        summary.cell(rr, 1).fill = PatternFill("solid", fgColor="4472C4")
        rr += 1
        for j, h in enumerate(["Reason", "Article Count", "% of Articles"], 1):
            c = summary.cell(rr, j, h)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="5B9BD5")
            c.border = BOX
        rr += 1
        for row in rows:
            for j, v in enumerate(row, 1):
                c = summary.cell(rr, j, v)
                c.border = BOX
                if j == 3:
                    c.number_format = '0.00"%"'
            rr += 1
        total_count = sum(row[1] for row in rows)
        for j, v in enumerate(["TOTAL ARTICLES", total_count, 100 if total_count else 0], 1):
            c = summary.cell(rr, j, v)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="D9EAF7")
            c.border = BOX
            if j == 3:
                c.number_format = '0.00"%"'
        rr += 2
    summary.column_dimensions["A"].width = 58
    summary.column_dimensions["B"].width = 18
    summary.column_dimensions["C"].width = 18
    summary.freeze_panes = "A4"
    return to_bytes(wb)


def page_reasons_return(st):
    st.title("Reasons for Return Consolidation")
    st.info(
        "Upload one or more office workbooks. Each workbook may contain multiple date-named sheets. "
        "The app consolidates Annexures I, II and III across all uploaded offices and dates, while retaining "
        "the source office and reporting date. A separate reasons summary is also included."
    )
    files = st.file_uploader(
        "Upload office raw Excel workbooks (one or more)", type=["xlsx", "xlsm"],
        accept_multiple_files=True, key="rrc_uploads"
    )
    if not files:
        st.caption("Expected input: date-named sheets containing Annexure I (office-wise), Annexure II (bulk customers), and Annexure III (individual returned articles).")
        return
    combined = {1: [], 2: [], 3: []}
    notes = []
    failures = []
    for f in files:
        try:
            extracted, file_notes = rrc_parse_file(f.name, f.getvalue())
            for k in (1, 2, 3):
                combined[k].extend(extracted[k])
            notes.extend(file_notes)
        except Exception as e:
            failures.append(f"{f.name}: {e}")
    for msg in failures:
        st.error(msg)
    for msg in notes:
        st.warning(msg)
    if not any(combined.values()):
        st.warning("No usable Annexure I, II or III rows were found in the uploaded workbooks.")
        return
    c1, c2, c3 = st.columns(3)
    c1.metric("Annexure I rows", f"{len(combined[1]):,}")
    c2.metric("Annexure II rows", f"{len(combined[2]):,}")
    c3.metric("Annexure III articles", f"{len(combined[3]):,}")
    try:
        output = rrc_make_workbook(combined)
    except Exception as e:
        st.error(f"Could not create the consolidation workbook: {e}")
        return
    st.download_button(
        "Download Reasons for Return Consolidation (Excel)", output,
        "Reasons_for_Return_Consolidation.xlsx", XLSX, type="primary"
    )
    tabs = st.tabs(["Annexure I", "Annexure II", "Annexure III", "Reasons Summary"])
    frames = [
        (RRC_I_HEAD, combined[1], 1), (RRC_II_HEAD, combined[2], 2),
        (RRC_III_HEAD, combined[3], 3)
    ]
    for tab, (heads, rows, kind) in zip(tabs[:3], frames):
        preview_rows = list(rows) + [rrc_total_row(kind, rows, heads)]
        tab.dataframe(pd.DataFrame(preview_rows, columns=heads), use_container_width=True, hide_index=True)
    with tabs[3]:
        sys_sum = pd.DataFrame(rrc_reason_summary(combined[3], 5),
                               columns=["Reason for return as per system", "Article Count", "% of Articles"])
        fb_sum = pd.DataFrame(rrc_reason_summary(combined[3], 7),
                              columns=["Actual reason / customer feedback", "Article Count", "% of Articles"])
        st.markdown("**Reason for return as per system**")
        st.dataframe(sys_sum, use_container_width=True, hide_index=True)
        st.markdown("**Customer feedback / actual reason for non-delivery**")
        st.dataframe(fb_sum, use_container_width=True, hide_index=True)



# ---------- 10) Circle-wise 24 SP / SPP / SPP PARSPL performance report ----------
R24_PRODUCTS = [
    ("24_SPEEDPOST_DOC", "24_SP_DOC"),
    ("24_SPEEDPOST_PARCEL", "24_SP_PARCEL"),
    ("24_SPP_PARSPL", "24_SPP_PARSPL"),
]
R24_REASON_ORDER = [
    "Addressee Absent",
    "Addressee Left without instructions",
    "Door locked",
    "Insufficient Address",
    "Missent/Redirection",
    "No such person in the Address",
    "Refused/Unclaimed",
    "Recalled",
    "Not Attempted",
]
R24_REASON_MAP = {
    "addressee absent": "Addressee Absent",
    "addressee absent[for enquiry]": "Addressee Absent",
    "addressee left without instructions": "Addressee Left without instructions",
    "door locked": "Door locked",
    "insufficient address": "Insufficient Address",
    "missent": "Missent/Redirection",
    "redirection": "Missent/Redirection",
    "no such person in the address": "No such person in the Address",
    "refused": "Refused/Unclaimed",
    "unclaimed": "Refused/Unclaimed",
    "recalled": "Recalled",
    # The supplied circle statement groups these operational remarks under Door locked.
    "intimation delivered": "Door locked",
    "on addressee instructions": "Door locked",
}


def r24_date_label(value):
    parsed = pd.to_datetime(value, errors="coerce")
    return parsed.strftime("%d.%m.%Y") if not pd.isna(parsed) else "Date not available"


def r24_prepare_frame(uploaded_file):
    raw = uploaded_file.getvalue()
    try:
        frame = pd.read_csv(io.BytesIO(raw), low_memory=False)
    except UnicodeDecodeError:
        frame = pd.read_csv(io.BytesIO(raw), encoding="latin1", low_memory=False)
    required = [
        "article_type", "delivery_circle", "booking_date", "assured_delivery_date",
        "delivery_attempted", "delivery_remarks"
    ]
    missing = [c for c in required if c not in frame.columns]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing))
    frame = frame.copy()
    frame["article_type"] = frame["article_type"].astype(str).str.strip()
    frame["delivery_circle"] = frame["delivery_circle"].fillna("Unknown Circle").astype(str).str.strip()
    frame["delivery_attempted"] = frame["delivery_attempted"].fillna("").astype(str).str.strip().str.upper()
    frame["delivery_remarks"] = frame["delivery_remarks"].fillna("").astype(str).str.strip()
    frame["Booking Date"] = pd.to_datetime(frame["booking_date"], errors="coerce").dt.strftime("%d.%m.%Y")
    frame["Assured Delivery Date"] = pd.to_datetime(frame["assured_delivery_date"], errors="coerce").dt.strftime("%d.%m.%Y")
    frame["Booking Date"] = frame["Booking Date"].fillna("Date not available")
    frame["Assured Delivery Date"] = frame["Assured Delivery Date"].fillna("Date not available")
    allowed = [p[0] for p in R24_PRODUCTS]
    frame = frame[frame["article_type"].isin(allowed)].copy()
    if frame.empty:
        raise ValueError("No 24 SP DOC, 24 SP PARCEL or 24 SPP PARSPL records were found in this file.")
    return frame


def r24_product_stats(group):
    total = len(group)
    attempted = int((group["delivery_attempted"] == "Y").sum())
    not_attempted = int((group["delivery_attempted"] != "Y").sum())
    remark_present = group["delivery_remarks"].ne("")
    delivered = int(((group["delivery_attempted"] == "Y") & (~remark_present)).sum())
    not_delivered = total - delivered
    return {
        "total": total,
        "attempted": attempted,
        "not_attempted": not_attempted,
        "delivered": delivered,
        "not_delivered": not_delivered,
        "remarks": remark_present,
    }


def r24_reason_counts(group):
    counts = {}
    for _, row in group.iterrows():
        if row["delivery_attempted"] != "Y":
            reason = "Not Attempted"
        else:
            raw_reason = str(row["delivery_remarks"]).strip()
            if not raw_reason:
                continue
            key = re.sub(r"\s+", " ", raw_reason).strip().lower()
            reason = R24_REASON_MAP.get(key, raw_reason.strip().title())
        counts[reason] = counts.get(reason, 0) + 1
    return counts


def r24_circle_table(frame):
    products = {}
    reason_maps = {}
    for raw_type, display in R24_PRODUCTS:
        part = frame[frame["article_type"] == raw_type]
        products[display] = r24_product_stats(part)
        reason_maps[display] = r24_reason_counts(part)
    reasons = list(R24_REASON_ORDER)
    extras = sorted(
        {reason for values in reason_maps.values() for reason in values if reason not in reasons},
        key=str.lower
    )
    reasons += extras
    return products, reason_maps, reasons


def r24_build_sheet(wb, circle, booking_date, assured_date, frame):
    products, reason_maps, reasons = r24_circle_table(frame)
    ws = wb.create_sheet()
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:G1")
    ws["A1"] = (
        f"24SPD/SPP/SPP SPL Delivery performance booking date {booking_date} "
        f"with assured delivery on {assured_date} - {circle}"
    )
    ws["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["A1"].fill = PatternFill("solid", fgColor="F8CBAD")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:G2")
    ws["A2"] = "Articles Received for Delivery"
    ws["A2"].font = Font(name="Times New Roman", bold=True)
    ws["A2"].alignment = Alignment(horizontal="center")
    ws["A2"].fill = PatternFill("solid", fgColor="FCE4D6")

    ws.merge_cells("A3:A4")
    ws["A3"] = "Particulars"
    ws["A3"].font = Font(name="Times New Roman", bold=True)
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A3"].fill = PatternFill("solid", fgColor="FCE4D6")
    for pidx, (_, display) in enumerate(R24_PRODUCTS):
        c1 = 2 + pidx * 2
        ws.merge_cells(start_row=3, start_column=c1, end_row=3, end_column=c1 + 1)
        ws.cell(3, c1, display)
        ws.cell(3, c1).font = Font(name="Times New Roman", bold=True)
        ws.cell(3, c1).alignment = Alignment(horizontal="center")
        ws.cell(3, c1).fill = PatternFill("solid", fgColor="FCE4D6")
        ws.cell(4, c1, "Articles")
        ws.cell(4, c1 + 1, "Percentage")
        for cc in (c1, c1 + 1):
            ws.cell(4, cc).font = Font(name="Times New Roman", bold=True)
            ws.cell(4, cc).alignment = Alignment(horizontal="center")
            ws.cell(4, cc).fill = PatternFill("solid", fgColor="FCE4D6")

    main_rows = [
        ("Total Articles", "total"),
        ("Delivery Attempted", "attempted"),
        ("Delivery Not Attempted", "not_attempted"),
        ("Delivered", "delivered"),
        ("Not delivered", "not_delivered"),
    ]
    row_num = 5
    for label, stat_key in main_rows:
        ws.cell(row_num, 1, label)
        if label in ("Delivery Attempted", "Delivered"):
            ws.cell(row_num, 1).font = Font(name="Times New Roman", bold=True)
        for pidx, (_, display) in enumerate(R24_PRODUCTS):
            stats = products[display]
            count = stats[stat_key]
            total = stats["total"]
            c1 = 2 + pidx * 2
            ws.cell(row_num, c1, count)
            ws.cell(row_num, c1 + 1, count / total if total else 0)
            ws.cell(row_num, c1 + 1).number_format = "0.00%"
        row_num += 1

    row_num += 1
    ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=7)
    ws.cell(row_num, 1, "Remarks for Non-Delivery Articles")
    ws.cell(row_num, 1).font = Font(name="Times New Roman", bold=True)
    ws.cell(row_num, 1).alignment = Alignment(horizontal="center")
    ws.cell(row_num, 1).fill = PatternFill("solid", fgColor="FCE4D6")
    row_num += 1

    for reason in reasons:
        ws.cell(row_num, 1, reason)
        for pidx, (_, display) in enumerate(R24_PRODUCTS):
            count = reason_maps[display].get(reason, 0)
            total = products[display]["total"]
            c1 = 2 + pidx * 2
            ws.cell(row_num, c1, count if count else None)
            ws.cell(row_num, c1 + 1, count / total if total and count else (0 if total else None))
            ws.cell(row_num, c1 + 1).number_format = "0.00%"
        row_num += 1

    ws.cell(row_num, 1, "Sub Total")
    ws.cell(row_num, 1).font = Font(name="Times New Roman", bold=True)
    for pidx, (_, display) in enumerate(R24_PRODUCTS):
        stats = products[display]
        c1 = 2 + pidx * 2
        ws.cell(row_num, c1, stats["not_delivered"])
        ws.cell(row_num, c1 + 1, stats["not_delivered"] / stats["total"] if stats["total"] else 0)
        ws.cell(row_num, c1 + 1).number_format = "0.00%"

    # Match the supplied statement's compact bordered table and peach headings.
    last_row = row_num
    for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=7):
        for cell in row:
            cell.border = BOX
            cell.alignment = Alignment(
                horizontal="center" if cell.column > 1 else "center",
                vertical="center", wrap_text=True
            )
            if cell.row >= 5 and cell.row != 11 and cell.row != row_num:
                cell.font = cell.font.copy(name="Times New Roman", size=10)
    for r in (5, 6, 7, 8, 9, row_num):
        for cell in ws[r]:
            cell.font = Font(name="Times New Roman", size=10, bold=(r in (6, 8, row_num)))
    for col, width in {"A": 36, "B": 13, "C": 13, "D": 13, "E": 13, "F": 15, "G": 13}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "B5"
    ws.auto_filter.ref = f"A4:G{last_row}"
    return {
        "circle": circle, "booking_date": booking_date, "assured_date": assured_date,
        "products": products, "reason_maps": reason_maps, "reasons": reasons,
    }


def r24_make_workbook(frame):
    wb = Workbook()
    wb.remove(wb.active)
    summaries = []
    groups = frame.groupby(
        ["delivery_circle", "Booking Date", "Assured Delivery Date"],
        dropna=False, sort=True
    )
    used_names = set()
    for (circle, booking_date, assured_date), group in groups:
        safe = re.sub(r"[\[\]\:\*\?\/\\]", " ", str(circle)).strip() or "Circle"
        base = (safe[:18] + " " + str(booking_date).replace(".", ""))[:31]
        name, suffix = base, 1
        while name in used_names:
            suffix += 1
            name = (base[:27] + f"_{suffix}")[:31]
        used_names.add(name)
        ws_info = r24_build_sheet(wb, circle, booking_date, assured_date, group)
        wb.active = wb.sheetnames.index(ws_info and wb.sheetnames[-1])
        wb[wb.sheetnames[-1]].title = name
        for (_, display) in R24_PRODUCTS:
            stat = ws_info["products"][display]
            summaries.append([
                circle, booking_date, assured_date, display, stat["total"],
                stat["attempted"], stat["delivered"], stat["not_delivered"],
                stat["delivered"] / stat["total"] if stat["total"] else 0,
                stat["not_delivered"] / stat["total"] if stat["total"] else 0,
            ])
    # First sheet gives a compact all-circle roll-up for easy checking.
    ws = wb.create_sheet("All Circles Summary", 0)
    headers = [
        "Delivery Circle", "Booking Date", "Assured Delivery Date", "Product",
        "Total Articles", "Delivery Attempted", "Delivered", "Not Delivered",
        "Delivered %", "Not Delivered %",
    ]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.border = BOX
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for item in summaries:
        ws.append(item)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.border = BOX
            if cell.column in (9, 10):
                cell.number_format = "0.00%"
    for col, width in {"A": 28, "B": 15, "C": 19, "D": 20, "E": 16, "F": 20, "G": 14, "H": 17, "I": 14, "J": 17}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:J{ws.max_row}"
    return to_bytes(wb), summaries




# --- 24 SHIPROCKET customer report (separate from the all-customer 24 report) ---
R24_SHIPROCKET_DEFAULT_DIVISION = {
    "DC Patancheru": "Sangareddy Division",
    "Lingampally DC": "Sangareddy Division",
    "IDC Kandlakoya": "Sangareddy Division",
    "NDC Chitrapuri Colony": "Hyderabad City Division",
    "Banjara Hills DC": "Hyderabad City Division",
    "Humayunnagar DC": "Hyderabad City Division",
    "Kothaguda DC": "Hyderabad City Division",
    "Sanathnagar IE DC": "Hyderabad City Division",
    "NDC Barkatpura": "Hyderabad South East Division",
    "NDC Kanchanbagh": "Hyderabad South East Division",
    "NDC Rajendranagar": "Hyderabad South East Division",
    "Vanasthalipuram IDC": "Hyderabad South East Division",
    "IDC Charminar": "Hyderabad South East Division",
    "NDC Ibrahim Bagh Lines": "Hyderabad South East Division",
    "Hyderabad GPO IDC": "Hyderabad GPO",
    "IDC Kukatpally": "Secunderabad Division",
    "Musheerabad IDC": "Secunderabad Division",
    "SECUNDERABAD IDC": "Secunderabad Division",
    "NDC Trimulgherry": "Secunderabad Division",
    "NDC ECIL": "Secunderabad Division",
    "IDC HAL": "Secunderabad Division",
    "IDC IDA Jeedimetla": "Secunderabad Division",
    "DC Uppal": "Secunderabad Division",
    "DC Shamirpet": "Secunderabad Division",
}
R24_SHIPROCKET_DIVISION_ORDER = [
    "Sangareddy Division", "Hyderabad City Division", "Secunderabad Division",
    "Hyderabad South East Division", "Hyderabad GPO"
]


def r24_shiprocket_prepare(raw_frame):
    required = ["customer_name", "article_type", "delivery_circle", "delivery_office_name",
                "delivered_within_SLA", "booking_date", "assured_delivery_date"]
    missing = [c for c in required if c not in raw_frame.columns]
    if missing:
        raise ValueError("Missing columns required for the Shiprocket report: " + ", ".join(missing))
    f = raw_frame.copy()
    f["customer_name"] = f["customer_name"].fillna("").astype(str).str.strip().str.upper()
    f = f[f["customer_name"].eq("SHIPROCKET LIMITED")].copy()
    f = f[f["article_type"].astype(str).str.strip().isin(
        ["24_SPP_PARSPL", "24_SPEEDPOST_DOC", "24_SPEEDPOST_PARCEL"]
    )].copy()
    if f.empty:
        raise ValueError("No 24-hour records for customer SHIPROCKET LIMITED were found.")
    f["delivery_circle"] = f["delivery_circle"].fillna("Unknown Circle").astype(str).str.strip()
    f["delivery_office_name"] = f["delivery_office_name"].fillna("Unknown Office").astype(str).str.strip()
    f["Booking Date"] = pd.to_datetime(f["booking_date"], errors="coerce").dt.strftime("%d.%m.%Y")
    f["Assured Date"] = pd.to_datetime(f["assured_delivery_date"], errors="coerce").dt.strftime("%d.%m.%Y")
    f["delivered_within_SLA"] = f["delivered_within_SLA"].fillna("").astype(str).str.strip().str.upper()
    return f


def r24_shiprocket_build_workbook(frame, division_mapping, circle):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    f = frame[frame["delivery_circle"].eq(circle)].copy()
    if f.empty:
        raise ValueError(f"No SHIPROCKET LIMITED 24-hour articles found for {circle}.")
    f["Division"] = f["delivery_office_name"].map(division_mapping).fillna("Unmapped / Other")
    # Delivery success is taken from the source export's delivered_within_SLA = Y flag.
    f["Successful"] = f["delivered_within_SLA"].eq("Y")
    group_cols = ["Division"]
    stats = f.groupby(group_cols, dropna=False).agg(
        received=("Successful", "size"),
        delivered=("Successful", "sum")
    ).reset_index()
    stats["success_pct"] = stats.apply(lambda r: r["delivered"] / r["received"] if r["received"] else 0, axis=1)
    order = {name: i for i, name in enumerate(R24_SHIPROCKET_DIVISION_ORDER)}
    stats["_order"] = stats["Division"].map(order).fillna(999)
    stats = stats.sort_values(["_order", "Division"]).drop(columns="_order")
    total_received = int(stats["received"].sum())
    total_delivered = int(stats["delivered"].sum())
    total_pct = total_delivered / total_received if total_received else 0

    wb = Workbook()
    ws = wb.active
    ws.title = "24 SHIPROCKET"
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:E1")
    dates = sorted(x for x in f["Booking Date"].dropna().unique())
    date_label = dates[0] if len(dates) == 1 else (f"{dates[0]} to {dates[-1]}" if dates else "Date not available")
    ws["A1"] = f"24 SHIPROCKET Division Wise Delivery Performance Dated {date_label}"
    ws["A1"].font = Font(name="Times New Roman", size=14, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    for cell, value in zip(["A2", "B2", "C2", "D2", "E2"],
                           ["#", "Division", "Articles Received", "Articles Delivered", "Successful Delivery %"]):
        ws[cell] = value
    for c in ws[2]:
        c.font = Font(name="Times New Roman", size=12, bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    row = 3
    for idx, rec in enumerate(stats.itertuples(index=False), 1):
        vals = [idx, rec.Division, int(rec.received), int(rec.delivered), float(rec.success_pct)]
        for col, value in enumerate(vals, 1):
            cell = ws.cell(row, col, value)
            cell.font = Font(name="Times New Roman", size=12)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row, 5).number_format = "0.00%"
        row += 1
    for col, value in enumerate(["", "", total_received, total_delivered, total_pct], 1):
        cell = ws.cell(row, col, value)
        cell.font = Font(name="Times New Roman", size=12, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if col == 5:
            cell.number_format = "0.00%"
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for rr in ws.iter_rows(min_row=1, max_row=row, min_col=1, max_col=5):
        for cell in rr:
            cell.border = border
    for col, width in {"A": 7, "B": 36, "C": 22, "D": 22, "E": 24}.items():
        ws.column_dimensions[col].width = width
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 32
    ws.freeze_panes = "A3"
    return to_bytes(wb), stats, (total_received, total_delivered, total_pct), date_label


def page_24_circle_report(st):
    st.title("24 Reports")
    st.info(
        "Upload the all-Circle ADD booking/delivery CSV. The app creates the all-customer "
        "24 SP DOC, 24 SP PARCEL and 24 SPP PARSPL report, and a separate 24 SHIPROCKET "
        "division-wise report for SHIPROCKET LIMITED. Other reports are unchanged."
    )
    uploaded = st.file_uploader(
        "Upload ADD booking/delivery raw data (CSV)", type=["csv"], key="r24_add_csv"
    )
    if not uploaded:
        st.caption(
            "The all-customer report excludes 48-hour products. The SHIPROCKET report "
            "filters customer_name = SHIPROCKET LIMITED and uses delivered_within_SLA = Y "
            "as the successful-delivery flag."
        )
        return
    try:
        raw_bytes = uploaded.getvalue()
        try:
            raw_frame = pd.read_csv(io.BytesIO(raw_bytes), low_memory=False)
        except UnicodeDecodeError:
            raw_frame = pd.read_csv(io.BytesIO(raw_bytes), encoding="latin1", low_memory=False)
        frame = r24_prepare_frame(uploaded)
    except Exception as exc:
        st.error(f"Could not read the ADD raw data: {exc}")
        return

    st.subheader("All-customer 24-hour report")
    circles = sorted(frame["delivery_circle"].dropna().unique().tolist())
    c1, c2, c3 = st.columns(3)
    c1.metric("Delivery circles", f"{len(circles):,}")
    c2.metric("24-hour articles", f"{len(frame):,}")
    c3.metric("Booking date(s)", f"{frame['Booking Date'].nunique():,}")
    output, summary_rows = r24_make_workbook(frame)
    st.download_button(
        "Download 24 Circle-wise Performance Report (Excel)",
        output, "24_Circle_wise_Delivery_Performance.xlsx", XLSX, type="primary"
    )
    choices = sorted(
        frame.groupby(["delivery_circle", "Booking Date", "Assured Delivery Date"], dropna=False).groups.keys(),
        key=lambda x: (str(x[0]), str(x[1]), str(x[2]))
    )
    selected = st.selectbox(
        "Preview circle / booking date / assured delivery date",
        choices,
        format_func=lambda x: f"{x[0]} | Booking: {x[1]} | Assured: {x[2]}",
        key="r24_preview_choice"
    )
    sample = frame[
        (frame["delivery_circle"] == selected[0]) &
        (frame["Booking Date"] == selected[1]) &
        (frame["Assured Delivery Date"] == selected[2])
    ]
    products, reason_maps, reasons = r24_circle_table(sample)
    preview_rows = []
    for label, key in [
        ("Total Articles", "total"), ("Delivery Attempted", "attempted"),
        ("Delivery Not Attempted", "not_attempted"), ("Delivered", "delivered"),
        ("Not delivered", "not_delivered")
    ]:
        row = {"Particulars": label}
        for _, display in R24_PRODUCTS:
            count = products[display][key]
            total = products[display]["total"]
            row[f"{display} Articles"] = count
            row[f"{display} Percentage"] = f"{count / total:.2%}" if total else "—"
        preview_rows.append(row)
    st.markdown("**Articles Received for Delivery**")
    st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)
    reason_rows = []
    for reason in reasons:
        row = {"Remarks for Non-Delivery Articles": reason}
        for _, display in R24_PRODUCTS:
            count = reason_maps[display].get(reason, 0)
            total = products[display]["total"]
            row[f"{display} Articles"] = count
            row[f"{display} Percentage"] = f"{count / total:.2%}" if total and count else "—"
        reason_rows.append(row)
    subtotal_row = {"Remarks for Non-Delivery Articles": "Sub Total"}
    for _, display in R24_PRODUCTS:
        subtotal_row[f"{display} Articles"] = products[display]["not_delivered"]
        total = products[display]["total"]
        subtotal_row[f"{display} Percentage"] = f"{products[display]['not_delivered'] / total:.2%}" if total else "—"
    reason_rows.append(subtotal_row)
    st.markdown("**Remarks for Non-Delivery Articles**")
    st.dataframe(pd.DataFrame(reason_rows), use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("24 SHIPROCKET — Division-wise Delivery Performance")
    try:
        ship = r24_shiprocket_prepare(raw_frame)
    except Exception as exc:
        st.warning(f"SHIPROCKET report unavailable: {exc}")
        return
    ship_circles = sorted(ship["delivery_circle"].dropna().unique().tolist())
    default_circle = "Telangana Circle" if "Telangana Circle" in ship_circles else ship_circles[0]
    ship_circle = st.selectbox(
        "SHIPROCKET delivery circle", ship_circles,
        index=ship_circles.index(default_circle), key="r24_ship_circle"
    )
    office_names = sorted(ship.loc[ship["delivery_circle"].eq(ship_circle), "delivery_office_name"].dropna().unique())
    map_df = pd.DataFrame({
        "Delivery Office": office_names,
        "Division": [R24_SHIPROCKET_DEFAULT_DIVISION.get(x, "Unmapped / Other") for x in office_names]
    })
    st.caption("Check or edit the office-to-division assignments before downloading. Unmapped offices are retained under 'Unmapped / Other'.")
    edited_map = st.data_editor(
        map_df, use_container_width=True, hide_index=True, key=f"r24_ship_divmap_{ship_circle}"
    )
    division_mapping = dict(zip(edited_map["Delivery Office"].astype(str), edited_map["Division"].astype(str)))
    try:
        ship_xlsx, ship_stats, totals, date_label = r24_shiprocket_build_workbook(ship, division_mapping, ship_circle)
    except Exception as exc:
        st.error(f"Could not create the SHIPROCKET report: {exc}")
        return
    a, b, c = st.columns(3)
    a.metric("SHIPROCKET articles received", f"{totals[0]:,}")
    b.metric("Articles delivered within SLA", f"{totals[1]:,}")
    c.metric("Successful delivery", f"{totals[2]:.2%}")
    st.dataframe(
        ship_stats[["Division", "received", "delivered", "success_pct"]].rename(columns={
            "received": "Articles Received", "delivered": "Articles Delivered",
            "success_pct": "Successful Delivery %"
        }).style.format({"Successful Delivery %": "{:.2%}"}),
        use_container_width=True, hide_index=True
    )
    st.download_button(
        "Download 24 SHIPROCKET Division-wise Report (Excel)",
        ship_xlsx, f"24_SHIPROCKET_Division_Wise_{ship_circle.replace(' ', '_')}.xlsx",
        XLSX, type="primary", key="r24_ship_download"
    )
    target = 0.90
    poor = ship_stats[ship_stats["success_pct"] < target]
    text_lines = [
        f"This is regarding the Delivery Performance Report 24 SHIPROCKET dated: {date_label}",
        "",
        f"1. Delivery Performance 24 SHIPROCKET - {ship_circle}:",
        "* Successful Daily Target : 90%",
        f"* Achieved Successful Delivery: {totals[2]:.2%}",
        "",
        "Poor Performing Division"
    ]
    if poor.empty:
        text_lines.append("* Nil")
    else:
        for rec in poor.itertuples(index=False):
            text_lines.append(f"* {rec.Division} : {rec.success_pct:.2%}")
    st.download_button(
        "Download 24 SHIPROCKET Text Report (.txt)",
        "\n".join(text_lines).encode("utf-8"),
        f"24_SHIPROCKET_Text_Report_{ship_circle.replace(' ', '_')}.txt",
        "text/plain", key="r24_ship_text"
    )



# ---------- D+0 Date-wise Division Reports ----------
def d0_datewise_read_upload(uploaded_file):
    """Read one uploaded D+0 raw file (CSV or Excel) into a dataframe."""
    raw_bytes = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file
    filename = getattr(uploaded_file, "name", "").lower()
    if filename.endswith((".xlsx", ".xlsm", ".xls")):
        try:
            return pd.read_excel(io.BytesIO(raw_bytes), sheet_name=0)
        except Exception as exc:
            raise ValueError(f"Could not read Excel file {getattr(uploaded_file, 'name', '')}: {exc}")
    try:
        return pd.read_csv(io.BytesIO(raw_bytes), low_memory=False)
    except Exception:
        return pd.read_csv(io.BytesIO(raw_bytes), encoding="latin1", low_memory=False)


def d0_datewise_prepare(raw_files):
    """Combine one or two raw D+0 CSV/Excel files and calculate daily performance rates."""
    if not isinstance(raw_files, (list, tuple)):
        raw_files = [raw_files]
    frames = [d0_datewise_read_upload(item) for item in raw_files if item is not None]
    if not frames:
        raise ValueError("Upload at least one NDC or IDC raw data file.")
    frame = pd.concat(frames, ignore_index=True, sort=False)
    # Normalize accidental whitespace in column headings while retaining source values.
    frame.columns = [str(c).strip() for c in frame.columns]
    required = [
        "Division Name", "Office Name", "receipt_date", "Received",
        "D0 Delivered", "D0 Redirected", "D0 Returned"
    ]
    missing = [c for c in required if c not in frame.columns]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing) +
                         ". Please check that the uploaded NDC and IDC files use the same raw D+0 column headings.")
    f = frame.copy()
    f["Division Name"] = f["Division Name"].fillna("").astype(str).str.strip()
    f["Office Name"] = f["Office Name"].fillna("").astype(str).str.strip()
    f["Report Date"] = pd.to_datetime(
        f["receipt_date"], errors="coerce", utc=True
    ).dt.tz_convert("Asia/Kolkata").dt.date
    for col in ("Received", "D0 Delivered", "D0 Redirected", "D0 Returned"):
        f[col] = pd.to_numeric(f[col], errors="coerce").fillna(0)
    f = f[(f["Division Name"] != "") & (f["Office Name"] != "") & f["Report Date"].notna()].copy()
    if f.empty:
        raise ValueError("No valid division, office and receipt-date records were found.")
    grouped = f.groupby(
        ["Division Name", "Report Date", "Office Name"], as_index=False
    )[["Received", "D0 Delivered", "D0 Redirected", "D0 Returned"]].sum()
    for metric, label in (("D0 Delivered", "D+0 Delivery %"),
                          ("D0 Redirected", "D+0 Redirection %"),
                          ("D0 Returned", "D+0 Return %")):
        grouped[label] = grouped.apply(
            lambda r, m=metric: r[m] / r["Received"] if r["Received"] else None,
            axis=1
        )
    return grouped


def d0_datewise_metric_view(part, metric_col, ascending=False):
    """Return dates, independently ordered offices, daily pivot and weighted totals."""
    dates = sorted(part["Report Date"].unique())
    totals = part.groupby("Office Name")[["Received", "D0 Delivered", "D0 Redirected", "D0 Returned"]].sum()
    metric_count = {
        "D+0 Delivery %": "D0 Delivered",
        "D+0 Redirection %": "D0 Redirected",
        "D+0 Return %": "D0 Returned",
    }[metric_col]
    rates = {}
    for office in totals.index:
        received = float(totals.at[office, "Received"])
        count = float(totals.at[office, metric_count])
        rates[office] = count / received if received else None
    if ascending:
        offices = sorted(
            totals.index,
            key=lambda office: (rates[office] is None, rates[office] if rates[office] is not None else float("inf"), office.casefold())
        )
    else:
        offices = sorted(totals.index, key=lambda x: x.casefold())
    pivot = part.pivot(index="Report Date", columns="Office Name", values=metric_col)
    return dates, offices, pivot, rates


def d0_datewise_workbook(grouped):
    # Rich-text runs let the metric word in each section heading use the
    # red emphasis shown in the user's sample, while the rest stays black.
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont

    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    title_font = Font(name="Times New Roman", size=14, bold=True, underline="single")
    heading_font = Font(name="Times New Roman", size=12, bold=True, underline="single")
    header_font = Font(name="Times New Roman", size=10, bold=True)
    body_font = Font(name="Times New Roman", size=10)
    metrics = [
        ("D+0 Delivery %", "Delivery Centers", False),
        ("D+0 Redirection %", "Redirection Centers", True),
        ("D+0 Return %", "Return Centers", True),
    ]
    divisions = sorted(grouped["Division Name"].unique(), key=lambda x: x.casefold())
    min_date, max_date = grouped["Report Date"].min(), grouped["Report Date"].max()

    for division in divisions:
        part = grouped[grouped["Division Name"].eq(division)].copy()
        ws = wb.create_sheet(division[:31])
        # Use the largest table width for centered report headings.
        max_offices = max(part["Office Name"].nunique(), 1)
        last_col = max_offices + 1
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        ws.cell(1, 1, "ANNEXURE-I")
        ws.cell(1, 1).font = title_font
        ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
        row = 3
        for metric_col, title, sort_ascending in metrics:
            dates, offices, pivot, rates = d0_datewise_metric_view(part, metric_col, sort_ascending)
            end_col = len(offices) + 1
            end_letter = L(end_col)
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=end_col)
            metric_word = title.replace(" Centers", "")
            normal_run = InlineFont(rFont="Times New Roman", sz=12, b=True, u="single", color="000000")
            red_run = InlineFont(rFont="Times New Roman", sz=12, b=True, u="single", color="FF0000")
            heading_text = CellRichText(
                TextBlock(normal_run, "D+0 "),
                TextBlock(red_run, metric_word),
                TextBlock(normal_run, " Performance of Delivery Centers in "),
                TextBlock(red_run, str(division)),
                TextBlock(normal_run, " for the period from"),
            )
            cell = ws.cell(row, 1, heading_text)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=end_col)
            cell = ws.cell(row + 1, 1, f"{min_date:%d.%m.%Y} to {max_date:%d.%m.%Y}")
            cell.font = heading_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            header_row = row + 3
            for col_idx, value in enumerate(["Date"] + offices, 1):
                cell = ws.cell(header_row, col_idx, value)
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = border
            for row_idx, report_date in enumerate(dates, header_row + 1):
                cell = ws.cell(row_idx, 1, report_date)
                cell.number_format = "dd-mm-yyyy"
                cell.font = body_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
                for col_idx, office in enumerate(offices, 2):
                    value = pivot.at[report_date, office] if report_date in pivot.index and office in pivot.columns else None
                    cell = ws.cell(row_idx, col_idx, value)
                    cell.number_format = "0.00%"
                    cell.font = body_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = border
            total_row = header_row + 1 + len(dates)
            total_cell = ws.cell(total_row, 1, "Total")
            total_cell.font = header_font
            total_cell.fill = PatternFill("solid", fgColor="D9EAD3")
            total_cell.border = border
            total_cell.alignment = Alignment(horizontal="center", vertical="center")
            for col_idx, office in enumerate(offices, 2):
                value = rates[office]
                cell = ws.cell(total_row, col_idx, value)
                cell.number_format = "0.00%"
                cell.font = header_font
                cell.fill = PatternFill("solid", fgColor="D9EAD3")
                cell.border = border
                cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[row].height = 24
            ws.row_dimensions[row + 1].height = 20
            ws.row_dimensions[header_row].height = 32
            row = total_row + 3

        ws.column_dimensions["A"].width = 15
        for col_idx in range(2, last_col + 1):
            office = max(
                (str(x) for x in part["Office Name"].unique()),
                key=len, default=""
            )
            ws.column_dimensions[L(col_idx)].width = max(15, min(25, len(office) + 2))
        ws.freeze_panes = "B7"
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_area = f"A1:{L(last_col)}{row - 1}"
        ws.sheet_properties.outlinePr.summaryBelow = True
    return to_bytes(wb), divisions, min_date, max_date


def d0_datewise_pdf(grouped):
    """Create a compact landscape PDF with exactly one page per division.

    Each office cell contains Delivery / Redirection / Return percentages for the date.
    Redirection and return office order is available in the Excel's separate tables.
    """
    try:
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_CENTER
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
        from reportlab.lib.units import mm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, PageBreak
    except ImportError:
        # Streamlit deployments sometimes do not install updated requirements.txt.
        # Keep PDF downloads working with a small built-in PDF writer (no extra package).
        return d0_datewise_pdf_native(grouped)

    buffer = io.BytesIO()
    page_size = landscape(A4)
    doc = SimpleDocTemplate(
        buffer, pagesize=page_size, rightMargin=7 * mm, leftMargin=7 * mm,
        topMargin=6 * mm, bottomMargin=6 * mm,
        title="D+0 Date-wise Division Reports", author="D+0 Analytics"
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("D0Title", parent=styles["Normal"], fontName="Times-Bold",
                                 fontSize=10, leading=11, alignment=TA_CENTER, spaceAfter=5)
    head_style = ParagraphStyle("D0Head", parent=styles["Normal"], fontName="Times-Bold",
                                fontSize=6, leading=6.5, alignment=TA_CENTER, wordWrap="CJK")
    cell_style = ParagraphStyle("D0Cell", parent=styles["Normal"], fontName="Times-Roman",
                                fontSize=5.8, leading=6.2, alignment=TA_CENTER)
    total_style = ParagraphStyle("D0Total", parent=cell_style, fontName="Times-Bold")
    divisions = sorted(grouped["Division Name"].unique(), key=lambda x: x.casefold())
    min_date, max_date = grouped["Report Date"].min(), grouped["Report Date"].max()
    width = page_size[0] - doc.leftMargin - doc.rightMargin
    story = []
    for idx, division in enumerate(divisions):
        part = grouped[grouped["Division Name"].eq(division)].copy()
        dates = sorted(part["Report Date"].unique())
        offices = sorted(part["Office Name"].unique(), key=lambda x: x.casefold())
        story.append(Paragraph("ANNEXURE-I", title_style))
        story.append(Paragraph(
            f"D+0 Date-wise Delivery, Redirection and Return Performance - {division}", title_style
        ))
        story.append(Paragraph(f"{min_date:%d.%m.%Y} to {max_date:%d.%m.%Y}", title_style))
        pivots = {
            label: part.pivot(index="Report Date", columns="Office Name", values=label)
            for label in ("D+0 Delivery %", "D+0 Redirection %", "D+0 Return %")
        }
        table_data = [[Paragraph("Date", head_style)] + [Paragraph(str(o).replace("&", "&amp;"), head_style) for o in offices]]
        for d in dates:
            row = [Paragraph(d.strftime("%d-%m-%Y"), cell_style)]
            for office in offices:
                vals = []
                for label in ("D+0 Delivery %", "D+0 Redirection %", "D+0 Return %"):
                    pivot = pivots[label]
                    v = pivot.at[d, office] if d in pivot.index and office in pivot.columns else None
                    vals.append(f"{v:.1%}" if pd.notna(v) else "—")
                row.append(Paragraph("D " + vals[0] + " | R " + vals[1] + " | Ret " + vals[2], cell_style))
            table_data.append(row)
        total = [Paragraph("Total", total_style)]
        office_totals = part.groupby("Office Name")[["Received", "D0 Delivered", "D0 Redirected", "D0 Returned"]].sum()
        for office in offices:
            rec = float(office_totals.at[office, "Received"])
            values = []
            for col in ("D0 Delivered", "D0 Redirected", "D0 Returned"):
                count = float(office_totals.at[office, col])
                values.append(f"{count / rec:.1%}" if rec else "—")
            total.append(Paragraph("D " + values[0] + " | R " + values[1] + " | Ret " + values[2], total_style))
        table_data.append(total)
        date_width = min(20 * mm, width * 0.12)
        office_width = (width - date_width) / max(len(offices), 1)
        table = Table(table_data, colWidths=[date_width] + [office_width] * len(offices), repeatRows=1)
        table.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.35, colors.black),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9EAF7")),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9EAD3")),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 1), ("RIGHTPADDING", (0, 0), (-1, -1), 1),
            ("TOPPADDING", (0, 0), (-1, -1), 1), ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
        ]))
        story.append(table)
        if idx < len(divisions) - 1:
            story.append(PageBreak())
    doc.build(story)
    return buffer.getvalue()



def d0_datewise_pdf_native(grouped):
    """Dependency-free PDF fallback: landscape A4, exactly one page per division."""
    page_w, page_h = 842.0, 595.0  # A4 landscape, points
    margin = 22.0
    objects = []
    page_ids = []
    font_obj = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
    font_bold_obj = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>"

    def pdf_escape(value):
        value = str(value).encode("latin-1", "replace").decode("latin-1")
        return value.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    def text_cmd(x, y, value, size=6, bold=False):
        font = "F2" if bold else "F1"
        return f"BT /{font} {size:.2f} Tf 1 0 0 1 {x:.2f} {y:.2f} Tm ({pdf_escape(value)}) Tj ET\n"

    divisions = sorted(grouped["Division Name"].dropna().unique(), key=lambda x: str(x).casefold())
    min_date, max_date = grouped["Report Date"].min(), grouped["Report Date"].max()
    for division in divisions:
        part = grouped[grouped["Division Name"].eq(division)].copy()
        dates = sorted(part["Report Date"].dropna().unique())
        offices = sorted(part["Office Name"].dropna().unique(), key=lambda x: str(x).casefold())
        date_w = 58.0
        usable_w = page_w - 2 * margin - date_w
        col_w = usable_w / max(len(offices), 1)
        # Reserve enough vertical space for all dates and a weighted Total row.
        top = page_h - 34
        header_h = 35
        row_h = min(14.0, max(8.0, (top - 70 - header_h) / (len(dates) + 1)))
        fs = max(3.2, min(7.0, col_w / 8.0))
        cmds = ["0 0 0 RG 0 0 0 rg 0.45 w\n"]
        cmds.append(text_cmd(page_w / 2 - 34, page_h - 18, "ANNEXURE-I", 11, True))
        title = f"D+0 Performance of Delivery, Redirection and Return Centers in {division}"
        title_fs = min(10.0, max(6.0, 760.0 / max(len(title), 1)))
        cmds.append(text_cmd(max(margin, (page_w - len(title) * title_fs * .48) / 2), page_h - 34, title, title_fs, True))
        period = f"{min_date:%d.%m.%Y} to {max_date:%d.%m.%Y}"
        cmds.append(text_cmd(page_w / 2 - len(period) * 3, page_h - 47, period, 7, True))

        x_positions = [margin, margin + date_w]
        for _ in offices:
            x_positions.append(x_positions[-1] + col_w)
        table_top = page_h - 58
        table_bottom = table_top - header_h - row_h * (len(dates) + 1)
        # Header background and grid.
        cmds.append(f"0.85 0.91 0.96 rg {margin:.2f} {table_top-header_h:.2f} {page_w-2*margin:.2f} {header_h:.2f} re f\n")
        cmds.append("0 0 0 rg 0 0 0 RG\n")
        cmds.append(f"0 0 0 RG 0.35 w {margin:.2f} {table_bottom:.2f} m {page_w-margin:.2f} {table_bottom:.2f} l S\n")
        for x in x_positions:
            cmds.append(f"{x:.2f} {table_bottom:.2f} m {x:.2f} {table_top:.2f} l S\n")
        cmds.append(f"{page_w-margin:.2f} {table_bottom:.2f} m {page_w-margin:.2f} {table_top:.2f} l S\n")
        cmds.append(text_cmd(margin + 4, table_top - 20, "Date", 7, True))
        for i, office in enumerate(offices):
            x = x_positions[i+1]
            name = str(office)
            # Fit long office names to the column; wrap to two compact lines.
            max_chars = max(5, int(col_w / max(fs * .52, 1)))
            chunks = [name[j:j+max_chars] for j in range(0, len(name), max_chars)][:3]
            for line_no, chunk in enumerate(chunks):
                tw = len(chunk) * fs * .48
                cmds.append(text_cmd(x + max(1, (col_w-tw)/2), table_top - 12 - line_no*8, chunk, fs, True))
        # Date rows and three metrics per office in each cell.
        y = table_top - header_h
        for d in dates:
            y_next = y - row_h
            cmds.append(f"{margin:.2f} {y_next:.2f} m {page_w-margin:.2f} {y_next:.2f} l S\n")
            cmds.append(text_cmd(margin + 3, y_next + row_h*.32, d.strftime("%d-%m-%Y"), 6, False))
            daily = part[part["Report Date"].eq(d)].groupby("Office Name")[["Received", "D0 Delivered", "D0 Redirected", "D0 Returned"]].sum()
            for i, office in enumerate(offices):
                rec = float(daily.at[office, "Received"]) if office in daily.index else 0.0
                vals = []
                for col in ("D0 Delivered", "D0 Redirected", "D0 Returned"):
                    cnt = float(daily.at[office, col]) if office in daily.index else 0.0
                    vals.append(f"{cnt/rec:.1%}" if rec else "—")
                label = f"D {vals[0]}  R {vals[1]}  Rt {vals[2]}"
                cell_fs = max(3.0, min(fs, col_w * 0.85 / max(len(label)*.5, 1)))
                cmds.append(text_cmd(x_positions[i+1] + 1.5, y_next + row_h*.32, label, cell_fs, False))
            y = y_next
        # Weighted period totals.
        y_next = y - row_h
        cmds.append(f"0.85 0.93 0.85 rg {margin:.2f} {y_next:.2f} {page_w-2*margin:.2f} {row_h:.2f} re f\n")
        cmds.append("0 0 0 rg 0 0 0 RG\n")
        cmds.append(f"0 0 0 RG 0.35 w {margin:.2f} {y_next:.2f} m {page_w-margin:.2f} {y_next:.2f} l S\n")
        cmds.append(text_cmd(margin + 3, y_next + row_h*.32, "Total", 6.5, True))
        totals = part.groupby("Office Name")[["Received", "D0 Delivered", "D0 Redirected", "D0 Returned"]].sum()
        for i, office in enumerate(offices):
            rec = float(totals.at[office, "Received"]) if office in totals.index else 0.0
            vals = []
            for col in ("D0 Delivered", "D0 Redirected", "D0 Returned"):
                cnt = float(totals.at[office, col]) if office in totals.index else 0.0
                vals.append(f"{cnt/rec:.1%}" if rec else "—")
            label = f"D {vals[0]}  R {vals[1]}  Rt {vals[2]}"
            cell_fs = max(3.0, min(fs, col_w * 0.85 / max(len(label)*.5, 1)))
            cmds.append(text_cmd(x_positions[i+1] + 1.5, y_next + row_h*.32, label, cell_fs, True))
        content = "".join(cmds).encode("latin-1", "replace")
        objects.append(("stream", content))
        page_ids.append(len(objects) - 1)

    # Assemble a small valid PDF with one page per division.
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>", None, font_obj, font_bold_obj]
    page_refs = []
    for content_index, (kind, content) in enumerate(objects):
        content_obj_id = len(objs) + 1
        objs.append(b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream")
        page_obj_id = len(objs) + 1
        page_refs.append(f"{page_obj_id} 0 R")
        objs.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {page_w:.0f} {page_h:.0f}] "
            f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {content_obj_id} 0 R >>".encode()
        )
    objs[1] = ("<< /Type /Pages /Kids [" + " ".join(page_refs) + f"] /Count {len(page_refs)} >>").encode()
    out = bytearray(b"%PDF-1.4\n% D0 Datewise report\n")
    offsets = [0]
    for i, obj in enumerate(objs, 1):
        offsets.append(len(out))
        out.extend(f"{i} 0 obj\n".encode() + obj + b"\nendobj\n")
    xref = len(out)
    out.extend(f"xref\n0 {len(objs)+1}\n0000000000 65535 f \n".encode())
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode())
    out.extend(f"trailer\n<< /Size {len(objs)+1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF".encode())
    return bytes(out)


def page_d0_datewise(st):
    st.title("D+0 Date-wise Division Reports")
    st.info(
        "Upload the NDC raw Excel and IDC raw Excel separately. Either upload is optional, so you may "
        "upload only one file when that is all you have; upload both to combine NDC and IDC data in one report. "
        "CSV files are also accepted. The report creates three date-wise performance tables for each division: "
        "D+0 Delivery, D+0 Redirection and D+0 Return. Delivery offices are alphabetical; Redirection and Return "
        "offices are independently sorted from lowest to highest weighted period percentage. Each percentage is "
        "calculated as the respective count divided by Received, and totals are weighted."
    )
    upload_col1, upload_col2 = st.columns(2)
    ndc_upload = upload_col1.file_uploader(
        "Upload NDC raw file (optional)", type=["xlsx", "xls", "xlsm", "csv"], key="d0_datewise_ndc_file"
    )
    idc_upload = upload_col2.file_uploader(
        "Upload IDC raw file (optional)", type=["xlsx", "xls", "xlsm", "csv"], key="d0_datewise_idc_file"
    )
    uploaded_files = [item for item in (ndc_upload, idc_upload) if item is not None]
    if not uploaded_files:
        st.caption("Upload at least one file to generate the report. You do not need to merge the NDC and IDC files manually.")
        return
    try:
        grouped = d0_datewise_prepare(uploaded_files)
        output, divisions, start_date, end_date = d0_datewise_workbook(grouped)
        pdf_output = d0_datewise_pdf(grouped)
    except Exception as exc:
        st.error(f"Could not prepare the D+0 date-wise report: {exc}")
        return
    a, b, c = st.columns(3)
    a.metric("Divisions", f"{len(divisions):,}")
    b.metric("Delivery offices", f"{grouped['Office Name'].nunique():,}")
    c.metric("Report dates", f"{grouped['Report Date'].nunique():,}")
    download_excel, download_pdf = st.columns(2)
    download_excel.download_button(
        "Download D+0 Date-wise Division Report (Excel)", output,
        f"D0_Date_Wise_Division_Report_{start_date:%d%m%Y}_{end_date:%d%m%Y}.xlsx",
        XLSX, type="primary", key="d0_datewise_download"
    )
    download_pdf.download_button(
        "Download D+0 Date-wise Division Report (PDF)", pdf_output,
        f"D0_Date_Wise_Division_Report_{start_date:%d%m%Y}_{end_date:%d%m%Y}.pdf",
        "application/pdf", key="d0_datewise_pdf_download"
    )
    st.caption(
        "Excel: one sheet per division with three separately titled sections: D+0 Delivery Performance, "
        "D+0 Redirection Performance and D+0 Return Performance. Redirection and Return offices are sorted low-to-high. "
        "PDF: one page per division, with all three percentages shown together for each office and date."
    )
    selected_division = st.selectbox(
        "Preview division", divisions, key="d0_datewise_preview_division"
    )
    selected_metric = st.selectbox(
        "Preview performance", ["D+0 Delivery %", "D+0 Redirection %", "D+0 Return %"],
        key="d0_datewise_preview_metric"
    )
    part = grouped[grouped["Division Name"].eq(selected_division)].copy()
    sort_ascending = selected_metric in ("D+0 Redirection %", "D+0 Return %")
    dates, offices, pivot, rates = d0_datewise_metric_view(part, selected_metric, sort_ascending)
    preview = pivot.reindex(index=dates, columns=offices).reset_index()
    preview = preview.rename(columns={"Report Date": "Date"})
    preview["Date"] = preview["Date"].map(lambda d: d.strftime("%d-%m-%Y"))
    for office in offices:
        preview[office] = preview[office].map(lambda x: f"{x:.2%}" if pd.notna(x) else "—")
    total_row = {"Date": "Total"}
    total_row.update({office: f"{rates[office]:.2%}" if rates[office] is not None else "—" for office in offices})
    preview = pd.concat([preview, pd.DataFrame([total_row])], ignore_index=True)
    st.subheader(f"{selected_division} — {selected_metric}")
    st.dataframe(preview, use_container_width=True, hide_index=True)


def main():
    import streamlit as st
    st.set_page_config(page_title="D+0 Analytics", layout="wide")
    if not login(st):
        return
    pages = {"Region wise D+0 Reports": page_region, "HQ D+0 Reports": page_hq,
             "Generate NDC / DC Reports": page_nd,
             "DCs Redirection Comparison": page_day, "Compare Two Periods": page_compare,
             "Text for DC/NDC/24 Reports": page_text, "DSS App report": page_dss,
             "COD Collection Report": page_cod,
             "24/48 Reports": page_2448,
             "Reasons for Return Consolidation": page_reasons_return,
             "24 Reports": page_24_circle_report,
             "D+0 Date-wise Reports": page_d0_datewise}
    pages[st.sidebar.radio("Select", list(pages))](st)


if __name__ == "__main__":
    main()
