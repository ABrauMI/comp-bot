"""
GPS Impact — Linear TV Competitive Report Builder
==================================================
Reads an AdImpact "Classic Spending Chart" .xlsx export and produces
a fully branded, formatted GPS Impact competitive TV report with three tabs:

    1. Competitive TV Report  — full detail: Candidate > Market > Type > Station
    2. Market Summary         — total spend & GRPs by market+type per candidate
    3. Week of [date]         — same as Market Summary but for the current week only

USAGE
-----
1. Upload the AdImpact source file and both .py files to a new chat session
2. Update the four CONFIG lines below
3. Run:  python3 GPS_Impact_TV_Report_Builder.py

CONFIG — only these four lines change per race
------
    SOURCE_FILE          path to the AdImpact "Classic Spending Chart" .xlsx export
    OUTPUT_FILE          desired output path/filename
    CURRENT_WEEK_DATE    the Monday start date of the current reporting week
                         (e.g. "May 12, 2026") — must match a date in the source file,
                         OR be set to the closest available date if not present.

REPORT RULES
------------
    - First week shown:  first week in the source file with any spend data.
                         If all data is in the future, starts at the current week.
    - Last week shown:   last week present in the source file.
    - Week of tab:       always the current week. If the current week isn't in the
                         source file, a "no data" placeholder tab is shown instead.

ADDING A NEW PARTY
------------------
    Add the party name to each PARTY_* dict below with appropriate hex colors.

REQUIREMENTS
------------
    pip install openpyxl pandas
    header_utils.py and gps_logo_dark.png must be in the same directory.
"""

import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

from header_utils import apply_header
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd

# Media-week convention: Tuesday is the first day of the reporting week
# (Tuesday → Monday). Eastern time governs the rollover.
MEDIA_WEEK_TZ      = ZoneInfo("America/New_York")
MEDIA_WEEK_FORMATS = ("%B %d, %Y", "%b %d, %Y")


def _parse_week(s):
    """Best-effort parse of an AdImpact row-1 week date. Returns datetime or
    None if no known format matches. Kept in sync with cli.py."""
    if not s:
        return None
    s = str(s).strip()
    for fmt in MEDIA_WEEK_FORMATS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def _current_media_week(now=None):
    """Returns the Tuesday-on-or-before today as a 'Month DD, YYYY' string.
    `now` is for tests; production uses America/New_York wall clock."""
    if now is None:
        now = datetime.now(MEDIA_WEEK_TZ)
    # isoweekday: Mon=1, Tue=2, ..., Sun=7. Walk back to the most recent Tue.
    days_back = (now.isoweekday() - 2) % 7
    return (now - timedelta(days=days_back)).strftime("%B %d, %Y")

# ══════════════════════════════════════════════════════════════════════════════
# STEP 0 — Classify committees as Candidate or Issue Group
# ══════════════════════════════════════════════════════════════════════════════

def classify_committees(cand_order):
    """
    Best-effort classification of each committee as 'Candidate' or 'Issue Group'.
    Signal: presence of ' for ' (case-insensitive) anywhere in the name suggests
    a candidate committee (e.g. 'Stanford for PA CD-03', 'Smith for Michigan Governor').
    Returns dict: {committee_name: 'Candidate' | 'Issue Group'}
    """
    result = {}
    for name in cand_order:
        if " for " in name.lower():
            result[name] = "Candidate"
        else:
            result[name] = "Issue Group"
    return result


# ══════════════════════════════════════════════════════════════════════════════
# CONFIG — update these four lines for each new report
# ══════════════════════════════════════════════════════════════════════════════
SOURCE_FILE       = '/mnt/user-data/uploads/Classic_Spending_Chart___SC.xlsx'
OUTPUT_FILE       = '/mnt/user-data/outputs/GPS_Impact_Competitive_TV_Report.xlsx'
CURRENT_WEEK_DATE = "May 12, 2026"
# ══════════════════════════════════════════════════════════════════════════════

# ── Brand colors ──────────────────────────────────────────────────────────────
NAVY       = "1F3355"
BLUE       = "2A669B"
RED        = "ED492E"
WHITE      = "FFFFFF"
TEAL       = "A0D1CD"
TEXT       = "1A1A2E"
LIGHT_GRAY = "F5F6F8"
DARK_GRAY  = "6B7280"
SPACER     = "E8E8E8"

# Party color palettes — add new parties here as needed
PARTY_BG    = {"Democrat": "EBF3FA", "Republican": "FEF3F0", "Independent": "F0F4E8"}
PARTY_MKT   = {"Democrat": "D8EDF8", "Republican": "F5D9CE", "Independent": "DDE8C8"}
PARTY_CAND  = {"Democrat": "B8D9F0", "Republican": "F5C8BC", "Independent": "B2CC9C"}
PARTY_TOTAL = {"Democrat": BLUE,     "Republican": RED,      "Independent": "4A7A2A"}
PARTY_HDR   = {"Democrat": BLUE,     "Republican": RED,      "Independent": "4A7A2A"}
PARTY_ALT   = {
    "Democrat":    ("EBF3FA", "DCE9F5"),
    "Republican":  ("FEF3F0", "FAE8E3"),
    "Independent": ("F0F4E8", "E3EDD8"),
}

# ── Border styles ─────────────────────────────────────────────────────────────
thin     = Side(style="thin",   color="E5E7EB")
thin_b   = Border(left=thin, right=thin, top=thin, bottom=thin)
tot_b    = Border(top=Side(style="medium", color=WHITE), bottom=Side(style="medium", color=WHITE),
                  left=Side(style="thin",  color=WHITE), right=Side(style="thin",   color=WHITE))
mkt_brd  = Border(top=Side(style="thin",   color="CCCCCC"), bottom=Side(style="thin", color="CCCCCC"),
                  left=thin, right=thin)
cand_brd = Border(top=Side(style="medium", color="888888"), bottom=Side(style="medium", color="555555"),
                  left=thin, right=thin)


# ══════════════════════════════════════════════════════════════════════════════
# STEP 1 — Detect layout from source file
# ══════════════════════════════════════════════════════════════════════════════

def detect_layout(source_file, current_week_date):
    """
    Returns (num_weeks, week_dates, current_week_idx, src).
    current_week_idx is None if the current week date isn't in the file.
    """
    src = pd.read_excel(source_file, header=None)
    week_dates = []
    for i in range(8, src.shape[1], 3):
        v = src.iloc[0, i]
        if pd.notna(v): week_dates.append(str(v))
        else: break
    num_weeks = len(week_dates)
    if num_weeks == 0:
        raise ValueError("No week dates found in source file row 1.")
    current_idx = next((i for i, d in enumerate(week_dates)
                        if d.strip() == current_week_date.strip()), None)
    return num_weeks, week_dates, current_idx, src


# ══════════════════════════════════════════════════════════════════════════════
# STEP 2 — Compute trimmed week range
# ══════════════════════════════════════════════════════════════════════════════

def compute_week_range(src, num_weeks, week_dates, current_week_date):
    """
    Returns (start_idx, end_idx, current_idx_or_none).

    - start_idx: first week with any spend data.
                 If all data is future (or no data), starts at current week.
    - end_idx:   last week in the file.
    - current_idx: index of current_week_date in week_dates, or None.
    """
    first_data_idx = None
    for wi in range(num_weeks):
        for si in range(2, len(src)):
            row = src.iloc[si]
            ig = pd.notna(row[0]) and str(row[0]).strip() == "Grand Total"
            ip = pd.notna(row[1]) and str(row[1]).strip() == "Party Total"
            if ig or ip: continue
            val = row[8 + wi * 3]
            if pd.notna(val) and val != 0:
                first_data_idx = wi; break
        if first_data_idx is not None: break

    current_idx = next((i for i, d in enumerate(week_dates)
                        if d.strip() == current_week_date.strip()), None)

    # Compare as datetimes — string compare lexicographs month names
    # ('August' < 'July' < 'May' as strings) which silently collapses the
    # report range whenever the rightmost month sorts before earlier ones.
    cur_dt   = _parse_week(current_week_date)
    first_dt = _parse_week(week_dates[first_data_idx]) if first_data_idx is not None else None
    all_future = (first_data_idx is None or
                  (cur_dt is not None and first_dt is not None and first_dt > cur_dt))

    if all_future:
        if current_idx is not None:
            start_idx = current_idx
        elif cur_dt is not None:
            start_idx = next(
                (i for i, d in enumerate(week_dates)
                 if (dt := _parse_week(d)) is not None and dt >= cur_dt),
                0,
            )
        else:
            start_idx = 0
    else:
        start_idx = first_data_idx

    return start_idx, num_weeks - 1, current_idx


# ══════════════════════════════════════════════════════════════════════════════
# STEP 3 — Parse source rows
# ══════════════════════════════════════════════════════════════════════════════

def load_source(src, num_weeks):
    cur_p = cur_c = cur_m = cur_t = None
    rows = []
    for si in range(2, len(src)):
        row = src.iloc[si]
        c0, c1, c2, c3, c4 = row[0], row[1], row[2], row[3], row[4]
        ig = pd.notna(c0) and str(c0).strip() == "Grand Total"
        ip = (not ig) and pd.notna(c1) and str(c1).strip() == "Party Total"
        if pd.notna(c0) and not ig: cur_p = str(c0).strip()
        if pd.notna(c1) and not ip: cur_c = str(c1).strip()
        if pd.notna(c2) and str(c2).strip() not in ("Total", ""): cur_m = str(c2).strip()
        if pd.notna(c3) and str(c3).strip() not in ("Total", ""): cur_t = str(c3).strip()
        gt_s = row[5] if pd.notna(row[5]) and row[5] != 0 else None
        gt_g = row[6] if pd.notna(row[6]) and row[6] != 0 else None
        weeks = [
            (float(row[8 + wi*3]) if pd.notna(row[8 + wi*3]) and row[8 + wi*3] != 0 else None,
             float(row[9 + wi*3]) if pd.notna(row[9 + wi*3]) and row[9 + wi*3] != 0 else None)
            for wi in range(num_weeks)
        ]
        rows.append({
            "party": cur_p, "candidate": cur_c, "market": cur_m, "type": cur_t,
            "station": str(c4).strip() if pd.notna(c4) else "",
            "gt_spend": float(gt_s) if gt_s else None,
            "gt_grp":   float(gt_g) if gt_g else None,
            "weeks": weeks,
            "row_type": "party_total" if ip else ("grand_total" if ig else "data"),
        })
    return rows


# ══════════════════════════════════════════════════════════════════════════════
# STEP 4 — Build enriched row list
#          Hierarchy: Candidate → Market → Type → Station
# ══════════════════════════════════════════════════════════════════════════════

def build_enriched(source_rows):
    """
    Groups rows as: Candidate -> Market -> Type -> Station.
    Each market+type group gets a subtotal row.
    Each candidate gets a total row (spend all types; GRPs broadcast only).
    """
    enriched = []; i = 0
    while i < len(source_rows):
        rd = source_rows[i]
        if rd["row_type"] != "data":
            enriched.append(rd); i += 1; continue

        cand_key = rd["candidate"]; cand_rows = []
        while i < len(source_rows) and source_rows[i]["row_type"] == "data" \
              and source_rows[i]["candidate"] == cand_key:
            cand_rows.append(source_rows[i]); i += 1

        # Group by market (preserving source order)
        mkt_order = []; mkt_groups = {}
        for r in cand_rows:
            m = r["market"]
            if m not in mkt_groups: mkt_order.append(m); mkt_groups[m] = []
            mkt_groups[m].append(r)

        for m in mkt_order:
            mrows = mkt_groups[m]
            # Within market, group by type (preserving source order)
            type_order = []; type_groups = {}
            for r in mrows:
                t = r["type"]
                if t not in type_groups: type_order.append(t); type_groups[t] = []
                type_groups[t].append(r)

            for t in type_order:
                trows = type_groups[t]
                enriched.extend(trows)
                # Market+type subtotal (skip for standalone non-DMA types)
                if m and m not in ("Satellite", "Regional Sports Network"):
                    enriched.append({"party": rd["party"], "candidate": cand_key,
                                     "market": m, "type": t,
                                     "station": f"{m} - {t} Total",
                                     "row_type": "mkt_subtotal"})

        bc = [r for r in cand_rows if r["type"] == "Broadcast"]
        enriched.append({"party": rd["party"], "candidate": cand_key,
                         "market": None, "type": None,
                         "station": f"{cand_key} Total",
                         "row_type": "cand_total", "cand_rows": cand_rows, "bc_rows": bc})
        enriched.append({"party": rd["party"], "candidate": cand_key, "row_type": "spacer"})

    return enriched


# ══════════════════════════════════════════════════════════════════════════════
# STEP 5 — Build the main "Competitive TV Report" tab
# ══════════════════════════════════════════════════════════════════════════════

def build_main_tab(wb, enriched, week_dates, num_weeks, cpp_info=None):
    GT_S = 5; GT_G = 6; WK_START = 7
    def wk(i): b = WK_START + i*3; return b, b+1, b+2
    LAST_COL = WK_START + num_weeks*3 - 1

    ws = wb.active; ws.title = "Competitive TV Report"
    ws.sheet_view.showGridLines = False

    for col, w in [('A', 28), ('B', 24), ('C', 12), ('D', 38)]:
        ws.column_dimensions[col].width = w
    ws.column_dimensions[get_column_letter(GT_S)].width = 14
    ws.column_dimensions[get_column_letter(GT_G)].width = 12
    for i in range(num_weeks):
        for col, w in zip(wk(i), [13, 10, 10]):
            ws.column_dimensions[get_column_letter(col)].width = w

    def hdr(cell, val, bg=NAVY, fsize=9):
        cell.value = val
        cell.font = Font(name="Calibri", bold=True, size=fsize, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=bg)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(right=Side(style="thin", color="2D4270"),
                             bottom=Side(style="medium", color=RED))

    def subhdr(cell, val):
        cell.value = val
        cell.font = Font(name="Calibri", bold=True, size=8, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(right=Side(style="thin", color="2D4270"),
                             bottom=Side(style="thin", color=RED))

    for r in [1, 2]:
        ws.row_dimensions[r].height = 50 if r == 1 else 8
        for c in range(1, LAST_COL + 1):
            ws.cell(r, c).fill = PatternFill("solid", fgColor=NAVY)

    ws.row_dimensions[3].height = 32
    for c, lbl in [(1, "CANDIDATE / COMMITTEE"), (2, "MARKET"),
                   (3, "TYPE"), (4, "STATION / NETWORK")]:
        ws.cell(3, c).value = lbl
        ws.cell(3, c).font = Font(name="Calibri", bold=True, size=9, color=WHITE)
        ws.cell(3, c).fill = PatternFill("solid", fgColor=NAVY)
        ws.cell(3, c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.cell(3, c).border = Border(right=Side(style="thin", color="2D4270"),
                                      bottom=Side(style="medium", color=RED))
    hdr(ws.cell(3, GT_S), "TOTAL SPEND")
    hdr(ws.cell(3, GT_G), "TOTAL GRPs")
    for i, d in enumerate(week_dates):
        sc, gc, cc = wk(i)
        ws.merge_cells(start_row=3, start_column=sc, end_row=3, end_column=cc)
        hdr(ws.cell(3, sc), d, fsize=8)

    ws.row_dimensions[4].height = 18
    for c in range(1, 5):
        ws.cell(4, c).fill = PatternFill("solid", fgColor=NAVY)
        ws.cell(4, c).border = Border(right=Side(style="thin", color="2D4270"),
                                      bottom=Side(style="thin", color=RED))
    subhdr(ws.cell(4, GT_S), "SPEND")
    subhdr(ws.cell(4, GT_G), "GRPs")
    for i in range(num_weeks):
        sc, gc, cc = wk(i)
        subhdr(ws.cell(4, sc), "SPEND")
        subhdr(ws.cell(4, gc), "GRPs")
        subhdr(ws.cell(4, cc), "CPP")

    DATA_START = 5; excel_row = DATA_START; row_positions = []
    for ri, rd in enumerate(enriched):
        rt = rd["row_type"]; party = rd.get("party") or ""
        if rt == "spacer":
            ws.row_dimensions[excel_row].height = 8
            for c in range(1, LAST_COL + 1):
                ws.cell(excel_row, c).fill = PatternFill("solid", fgColor=SPACER)
                ws.cell(excel_row, c).border = Border()
            row_positions.append((ri, excel_row, rt)); excel_row += 1; continue

        ws.row_dimensions[excel_row].height = 16
        if rt == "grand_total":   bg=NAVY; fc=WHITE; bold=True;  brd=tot_b
        elif rt == "party_total": bg=PARTY_TOTAL.get(party,NAVY); fc=WHITE; bold=True; brd=tot_b
        elif rt == "cand_total":  bg=PARTY_CAND.get(party,LIGHT_GRAY); fc=TEXT; bold=True; brd=cand_brd
        elif rt == "mkt_subtotal":bg=PARTY_MKT.get(party,LIGHT_GRAY);  fc=TEXT; bold=True; brd=mkt_brd
        else:                     bg=PARTY_BG.get(party,LIGHT_GRAY);   fc=TEXT; bold=False; brd=thin_b
        tf = PatternFill("solid", fgColor=bg)

        def dc(cell, val, fmt="$#,##0", halign="right"):
            cell.value = val
            cell.font = Font(name="Calibri", bold=bold, size=9, color=fc)
            cell.fill = tf; cell.number_format = fmt
            cell.alignment = Alignment(horizontal=halign, vertical="center",
                                       indent=1 if halign == "left" else 0)
            cell.border = brd

        if rt in ("grand_total", "party_total"):
            lbl = "GRAND TOTAL" if rt == "grand_total" else f"{party.upper()} PARTY TOTAL"
            ws.merge_cells(start_row=excel_row, start_column=1, end_row=excel_row, end_column=4)
            c = ws.cell(excel_row, 1); c.value = lbl
            c.font = Font(name="Calibri", bold=True, size=10, color=WHITE)
            c.fill = tf; c.alignment = Alignment(horizontal="center", vertical="center"); c.border = brd
            for col in range(2, 5): ws.cell(excel_row, col).fill = tf; ws.cell(excel_row, col).border = brd
        elif rt in ("mkt_subtotal", "cand_total"):
            for col in range(1, 4):
                ws.cell(excel_row, col).fill = tf; ws.cell(excel_row, col).border = brd
                ws.cell(excel_row, col).value = None
            dc(ws.cell(excel_row, 4), rd["station"], fmt="@", halign="left")
        else:
            for col, val, ha in [(1, rd["candidate"], "center"), (2, rd["market"], "center"),
                                 (3, rd["type"], "center"), (4, rd["station"], "left")]:
                c = ws.cell(excel_row, col); c.value = val
                c.font = Font(name="Calibri", bold=(col == 1), size=9, color=fc); c.fill = tf
                c.alignment = Alignment(horizontal=ha, vertical="center", wrap_text=True,
                                        indent=1 if ha == "left" else 0)
                c.border = brd

        dc(ws.cell(excel_row, GT_S), rd.get("gt_spend"), "$#,##0")
        dc(ws.cell(excel_row, GT_G), rd.get("gt_grp"),   "#,##0")
        for i, (sv, gv) in enumerate(rd.get("weeks", [(None, None)] * num_weeks)):
            sc, gc, cc = wk(i)
            dc(ws.cell(excel_row, sc), sv, "$#,##0")
            dc(ws.cell(excel_row, gc), gv, "#,##0")
            dc(ws.cell(excel_row, cc), None)
        row_positions.append((ri, excel_row, rt)); excel_row += 1

    # SUM formulas
    er_map = {ri: er for ri, er, rt in row_positions}
    for ri, rd in enumerate(enriched):
        rt = rd["row_type"]
        if rt == "spacer": continue
        er = er_map[ri]; party = rd.get("party") or ""
        if rt == "grand_total":   bg=NAVY; fc=WHITE; bold=True;  brd=tot_b
        elif rt == "party_total": bg=PARTY_TOTAL.get(party,NAVY); fc=WHITE; bold=True; brd=tot_b
        elif rt == "cand_total":  bg=PARTY_CAND.get(party,LIGHT_GRAY); fc=TEXT; bold=True; brd=cand_brd
        elif rt == "mkt_subtotal":bg=PARTY_MKT.get(party,LIGHT_GRAY);  fc=TEXT; bold=True; brd=mkt_brd
        else:                     bg=PARTY_BG.get(party,LIGHT_GRAY);   fc=TEXT; bold=False; brd=thin_b
        tf = PatternFill("solid", fgColor=bg)

        def num(cell, val, fmt="$#,##0"):
            cell.value = val; cell.font = Font(name="Calibri", bold=bold, size=9, color=fc)
            cell.fill = tf; cell.number_format = fmt
            cell.alignment = Alignment(horizontal="right", vertical="center"); cell.border = brd

        def sf(cell, row_list, col, fmt="$#,##0"):
            refs = [f"{get_column_letter(col)}{r}" for r in row_list if r]
            cell.value = f"=SUM({','.join(refs)})" if refs else None
            cell.font = Font(name="Calibri", bold=bold, size=9, color=fc); cell.fill = tf
            cell.number_format = fmt
            cell.alignment = Alignment(horizontal="right", vertical="center"); cell.border = brd

        if rt == "data":
            # Weekly cells stay as raw values from the source — those are the
            # source-of-truth Imani/Stevon may hand-edit when AdImpact is wrong.
            # GRPs: Broadcast rows use CPP-derived formula; Cable/Radio left blank.
            is_bc = rd.get("type") == "Broadcast"
            week_s_refs, week_g_refs = [], []
            for i, (sv, gv) in enumerate(rd["weeks"]):
                sc, gc, cc = wk(i)
                num(ws.cell(er, sc), sv, "$#,##0")
                # GRP cell
                gc_cell = ws.cell(er, gc)
                if is_bc and cpp_info is not None:
                    cpp_formula = _cpp_lookup_formula(
                        cpp_info, rd["candidate"], rd["market"], i
                    )
                    if cpp_formula:
                        sl = get_column_letter(sc)
                        # GRP = Spend / CPP, but only when spend > 0 and CPP > 0
                        grp_formula = (
                            f"=IF(OR({sl}{er}=0,{cpp_formula[1:]}=0),\"\","
                            f"{sl}{er}/({cpp_formula[1:]}))"
                        )
                        gc_cell.value = grp_formula
                        gc_cell.font  = Font(name="Calibri", bold=bold, size=9, color=fc)
                        gc_cell.fill  = tf
                        gc_cell.number_format = '#,##0;-#,##0;""'
                        gc_cell.alignment = Alignment(horizontal="right", vertical="center")
                        gc_cell.border = brd
                    else:
                        num(gc_cell, None, "#,##0")
                else:
                    # Cable / Radio — leave GRP blank
                    num(gc_cell, None, "#,##0")
                num(ws.cell(er, cc), None)
                week_s_refs.append(f"{get_column_letter(sc)}{er}")
                if is_bc:
                    week_g_refs.append(f"{get_column_letter(gc)}{er}")
            ts = ws.cell(er, GT_S)
            ts.value = f"=SUM({','.join(week_s_refs)})" if week_s_refs else None
            ts.font = Font(name="Calibri", bold=bold, size=9, color=fc); ts.fill = tf
            ts.number_format = '$#,##0;-$#,##0;""'
            ts.alignment = Alignment(horizontal="right", vertical="center"); ts.border = brd
            tg = ws.cell(er, GT_G)
            tg.value = f"=SUM({','.join(week_g_refs)})" if week_g_refs else None
            tg.font = Font(name="Calibri", bold=bold, size=9, color=fc); tg.fill = tf
            tg.number_format = '#,##0;-#,##0;""'
            tg.alignment = Alignment(horizontal="right", vertical="center"); tg.border = brd

        elif rt == "mkt_subtotal":
            is_bc = rd.get("type") == "Broadcast"
            mkt_ers = [er_map[j] for j, e in enumerate(enriched)
                       if e["row_type"] == "data" and e.get("market") == rd["market"]
                       and e.get("type") == rd["type"] and e.get("candidate") == rd["candidate"]]
            sf(ws.cell(er, GT_S), mkt_ers, GT_S, "$#,##0")
            sf(ws.cell(er, GT_G), mkt_ers if is_bc else [], GT_G, "#,##0")
            for i in range(num_weeks):
                sc, gc, cc = wk(i)
                sf(ws.cell(er, sc), mkt_ers, sc, "$#,##0")
                sf(ws.cell(er, gc), mkt_ers if is_bc else [], gc, "#,##0")
                if is_bc:
                    sl = get_column_letter(sc); gl = get_column_letter(gc)
                    cpp = ws.cell(er, cc)
                    cpp.value = f"=IF({gl}{er}=0,\"\",{sl}{er}/{gl}{er})"
                    cpp.font = Font(name="Calibri", bold=bold, size=9, color=fc)
                    cpp.fill = tf; cpp.number_format = "$#,##0"
                    cpp.alignment = Alignment(horizontal="right", vertical="center"); cpp.border = brd
                else:
                    num(ws.cell(er, cc), None)

        elif rt == "cand_total":
            # Spend: all mkt_subtotal rows + orphan data rows (Satellite/RSN)
            covered_mkts = {e.get("market") for j, e in enumerate(enriched)
                            if e["row_type"] == "mkt_subtotal"
                            and e.get("candidate") == rd["candidate"]}
            all_mkt_sub_ers = [er_map[j] for j, e in enumerate(enriched)
                               if e["row_type"] == "mkt_subtotal"
                               and e.get("candidate") == rd["candidate"]]
            orphan_ers = [er_map[j] for j, e in enumerate(enriched)
                          if e["row_type"] == "data"
                          and e.get("candidate") == rd["candidate"]
                          and e.get("market") not in covered_mkts]
            all_spend_ers = all_mkt_sub_ers + orphan_ers
            # GRPs: broadcast mkt_subtotals + broadcast orphans only
            bc_mkt_sub_ers = [er_map[j] for j, e in enumerate(enriched)
                              if e["row_type"] == "mkt_subtotal"
                              and e.get("candidate") == rd["candidate"]
                              and e.get("type") == "Broadcast"]
            bc_orphan_ers = [er_map[j] for j, e in enumerate(enriched)
                             if e["row_type"] == "data"
                             and e.get("candidate") == rd["candidate"]
                             and e.get("type") == "Broadcast"
                             and e.get("market") not in covered_mkts]
            all_grp_ers = bc_mkt_sub_ers + bc_orphan_ers
            sf(ws.cell(er, GT_S), all_spend_ers, GT_S, "$#,##0")
            sf(ws.cell(er, GT_G), all_grp_ers,   GT_G, "#,##0")
            for i in range(num_weeks):
                sc, gc, cc = wk(i)
                sf(ws.cell(er, sc), all_spend_ers, sc, "$#,##0")
                sf(ws.cell(er, gc), all_grp_ers,   gc, "#,##0")
                num(ws.cell(er, cc), None)

        elif rt == "party_total":
            cand_ers = [er_map[j] for j, e in enumerate(enriched)
                        if e["row_type"] == "cand_total" and e.get("party") == party]
            sf(ws.cell(er, GT_S), cand_ers, GT_S, "$#,##0")
            sf(ws.cell(er, GT_G), cand_ers, GT_G, "#,##0")
            for i in range(num_weeks):
                sc, gc, cc = wk(i)
                sf(ws.cell(er, sc), cand_ers, sc, "$#,##0")
                sf(ws.cell(er, gc), cand_ers, gc, "#,##0")
                num(ws.cell(er, cc), None)

        elif rt == "grand_total":
            pt_ers = [er_map[j] for j, e in enumerate(enriched) if e["row_type"] == "party_total"]
            sf(ws.cell(er, GT_S), pt_ers, GT_S, "$#,##0")
            sf(ws.cell(er, GT_G), pt_ers, GT_G, "#,##0")
            for i in range(num_weeks):
                sc, gc, cc = wk(i)
                sf(ws.cell(er, sc), pt_ers, sc, "$#,##0")
                sf(ws.cell(er, gc), pt_ers, gc, "#,##0")
                num(ws.cell(er, cc), None)

    # Col B (Market) merges — data + mkt_subtotal rows so the market label
    # spans through its own subtotal row.
    # Col C (Type) merges — data rows only (subtotal rows leave col C blank).
    DATA_ERS     = [er for _, er, rt in row_positions if rt == "data"]
    B_MERGE_ERS  = [er for _, er, rt in row_positions if rt in ("data", "mkt_subtotal")]
    ri_map       = {er: ri for ri, er, rt in row_positions}

    def remerge(col, source_ers, key_fn, val_fn):
        groups = []; ck = None; cs = None
        for er in source_ers:
            k = key_fn(enriched[ri_map[er]])
            if k != ck:
                if ck is not None: groups.append((val_fn(ck), cs, er - 1))
                ck = k; cs = er
        if ck is not None: groups.append((val_fn(ck), cs, source_ers[-1]))
        for val, rs, re in groups:
            xl = [e for e in source_ers if rs <= e <= re]
            if not xl: continue
            xs, xe = xl[0], xl[-1]; party = enriched[ri_map[xs]]["party"]
            bg2 = PARTY_BG.get(party, LIGHT_GRAY)
            if xs == xe:
                ws.cell(xs, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                continue
            ws.merge_cells(start_row=xs, start_column=col, end_row=xe, end_column=col)
            mc = ws.cell(xs, col); mc.value = val
            mc.font = Font(name="Calibri", bold=False, size=9, color=TEXT)
            mc.fill = PatternFill("solid", fgColor=bg2)
            mc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            mc.border = thin_b

    remerge(2, B_MERGE_ERS, lambda rd: (rd["candidate"], rd["market"]),             lambda k: k[1])
    remerge(3, DATA_ERS,    lambda rd: (rd["candidate"], rd["market"], rd["type"]), lambda k: k[2])

    # Col A candidate spans
    cand_blocks = {}
    for ri, er, rt in row_positions:
        rd = enriched[ri]
        if rt in ("data", "mkt_subtotal", "cand_total"):
            cand = rd.get("candidate"); party = rd.get("party")
            if cand not in cand_blocks: cand_blocks[cand] = {"party": party, "start": er, "end": er}
            cand_blocks[cand]["end"] = er
    for cand, info in cand_blocks.items():
        bg = PARTY_BG.get(info["party"], LIGHT_GRAY)
        r_start, r_end = info["start"], info["end"]
        if r_start == r_end:
            ws.cell(r_start, 1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            continue
        ws.merge_cells(start_row=r_start, start_column=1, end_row=r_end, end_column=1)
        mc = ws.cell(r_start, 1); mc.value = cand
        mc.font = Font(name="Calibri", bold=True, size=9, color=TEXT)
        mc.fill = PatternFill("solid", fgColor=bg)
        mc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        mc.border = thin_b

    # Footer
    footer_r = excel_row + 1; ws.row_dimensions[footer_r].height = 18
    ws.merge_cells(start_row=footer_r, start_column=1, end_row=footer_r, end_column=LAST_COL)
    c = ws.cell(footer_r, 1); c.value = "Report prepared by GPS Impact  |  Confidential"
    c.font = Font(name="Calibri", italic=True, size=8, color=DARK_GRAY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.fill = PatternFill("solid", fgColor=LIGHT_GRAY)
    c.border = Border(top=Side(style="thin", color="D1D5DB"))

    ws.freeze_panes = "G5"; ws.print_title_rows = "1:4"
    ws.page_setup.orientation = "landscape"
    apply_header(ws, LAST_COL, title_col=4)

    # Return a lookup index so summary tabs can reference main tab cells directly.
    # Keys: ("mkt_subtotal", candidate, market, type) -> excel_row
    #       ("cand_total",   candidate)               -> excel_row
    main_tab_row_index = {}
    for ri, er, rt in row_positions:
        rd = enriched[ri]
        if rt == "mkt_subtotal":
            main_tab_row_index[("mkt_subtotal", rd["candidate"], rd["market"], rd["type"])] = er
        elif rt == "cand_total":
            main_tab_row_index[("cand_total", rd["candidate"])] = er
    return main_tab_row_index


# ══════════════════════════════════════════════════════════════════════════════
# STEP 6 — Aggregate data for summary tabs (by candidate -> market -> type)
# ══════════════════════════════════════════════════════════════════════════════

def aggregate_for_summary(src, num_weeks, current_idx):
    """
    Returns (cand_order, cand_data) where cand_data[cand] = {
        party, mkt_order,
        mkts: {mkt: {type_order, types: {type: {gt_spend, gt_grp, wk_spend, wk_grp}}}}
    }
    """
    cur_p = cur_c = cur_m = cur_t = None
    cand_data = {}; cand_order = []

    for si in range(2, len(src)):
        row = src.iloc[si]; c0, c1, c2, c3 = row[0], row[1], row[2], row[3]
        ig = pd.notna(c0) and str(c0).strip() == "Grand Total"
        ip = (not ig) and pd.notna(c1) and str(c1).strip() == "Party Total"
        if ig or ip: continue
        if pd.notna(c0): cur_p = str(c0).strip()
        if pd.notna(c1): cur_c = str(c1).strip()
        if pd.notna(c2) and str(c2).strip() not in ("Total", ""): cur_m = str(c2).strip()
        if pd.notna(c3) and str(c3).strip() not in ("Total", ""): cur_t = str(c3).strip()
        if not cur_m or not cur_t: continue

        is_bc = (cur_t == "Broadcast")
        gt_s  = row[5] if pd.notna(row[5]) and row[5] != 0 else None
        gt_g  = row[6] if pd.notna(row[6]) and row[6] != 0 else None
        wk_s_col = 8 + current_idx * 3
        wk_g_col = 9 + current_idx * 3
        wk_s = float(row[wk_s_col]) if pd.notna(row[wk_s_col]) and row[wk_s_col] != 0 else None
        wk_g = float(row[wk_g_col]) if pd.notna(row[wk_g_col]) and row[wk_g_col] != 0 and is_bc else None

        if cur_c not in cand_data:
            cand_data[cur_c] = {"party": cur_p, "mkt_order": [], "mkts": {}}
            cand_order.append(cur_c)
        cd = cand_data[cur_c]
        if cur_m not in cd["mkts"]:
            cd["mkts"][cur_m] = {"type_order": [], "types": {}}
            cd["mkt_order"].append(cur_m)
        md = cd["mkts"][cur_m]
        if cur_t not in md["types"]:
            md["types"][cur_t] = {"gt_spend": 0.0, "gt_grp": 0.0,
                                   "wk_spend": 0.0, "wk_grp": 0.0}
            md["type_order"].append(cur_t)
        td = md["types"][cur_t]
        if gt_s: td["gt_spend"] += float(gt_s)
        if gt_g and is_bc: td["gt_grp"] += float(gt_g)
        if wk_s: td["wk_spend"] += wk_s
        if wk_g: td["wk_grp"]   += wk_g

    return cand_order, cand_data


# ══════════════════════════════════════════════════════════════════════════════
# STEP 7 — Build a Market Summary tab (shared logic for both summary tabs)
# ══════════════════════════════════════════════════════════════════════════════

def build_summary_tab(wb, tab_name, spend_key, grp_key,
                      title_text, cand_order, cand_data, skip_empty=False,
                      main_tab_row_index=None, week_idx=None):
    """
    spend_key / grp_key: keys into cand_data for spend values (still read from
        aggregate_for_summary for spend). GRPs are always cross-sheet formulas
        referencing the Competitive TV Report tab when main_tab_row_index is
        provided, so they stay live with the CPP Input values.

    main_tab_row_index: dict returned by build_main_tab — maps
        ("mkt_subtotal", cand, mkt, type) -> main tab excel row
        ("cand_total",   cand)            -> main tab excel row

    week_idx: for the "Week of" tab, the index (0-based) of the current week
        column in the main tab. When None, GT_G (col F) is used (Market Summary).
    """
    MAIN = "'Competitive TV Report'"
    GT_S_COL = "E"         # Grand-total Spend column in main tab
    GT_G_COL = "F"         # Grand-total GRP column in main tab
    WK_START = 7           # first week block starts at col 7 (1-based) in main tab

    def spend_ref(main_row, wi):
        """Cross-sheet reference to the Spend cell for a given main-tab row."""
        if wi is None:
            # Market Summary: use GT_S column (grand total spend)
            return f"={MAIN}!{GT_S_COL}{main_row}"
        else:
            # Week of tab: use the weekly spend column for week wi
            spend_col = get_column_letter(WK_START + wi * 3)  # spend col within week block
            return f"={MAIN}!{spend_col}{main_row}"

    def grp_ref(main_row, wi):
        """Cross-sheet reference to the GRP cell for a given main-tab row."""
        if wi is None:
            # Market Summary: use GT_G column (grand total GRPs)
            return f"={MAIN}!{GT_G_COL}{main_row}"
        else:
            # Week of tab: use the weekly GRP column for week wi
            grp_col = get_column_letter(WK_START + wi * 3 + 1)  # +1 = GRP col within week block
            return f"={MAIN}!{grp_col}{main_row}"

    if tab_name in wb.sheetnames: del wb[tab_name]
    ws = wb.create_sheet(tab_name)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 42
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 14

    ws.row_dimensions[1].height = 24
    ws.merge_cells("A1:C1")
    c = ws.cell(1, 1); c.value = title_text
    c.font = Font(name="Calibri", bold=True, size=12, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.border = Border(bottom=Side(style="medium", color=RED))
    for col in [2, 3]:
        ws.cell(1, col).fill = PatternFill("solid", fgColor=NAVY)

    excel_row = 2
    for cand in cand_order:
        cd = cand_data[cand]; party = cd["party"]
        hdr_bg = PARTY_HDR.get(party, NAVY)
        alt1, alt2 = PARTY_ALT.get(party, (LIGHT_GRAY, LIGHT_GRAY))

        if skip_empty:
            total = sum(td[spend_key] for md in cd["mkts"].values()
                        for td in md["types"].values())
            if not total: continue

        # Candidate header
        ws.row_dimensions[excel_row].height = 20
        ws.merge_cells(start_row=excel_row, start_column=1, end_row=excel_row, end_column=3)
        c = ws.cell(excel_row, 1); c.value = cand
        c.font = Font(name="Calibri", bold=True, size=11, color=WHITE)
        c.fill = PatternFill("solid", fgColor=hdr_bg)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c.border = Border(bottom=Side(style="medium", color=WHITE))
        for col in [2, 3]: ws.cell(excel_row, col).fill = PatternFill("solid", fgColor=hdr_bg)
        excel_row += 1

        # Column headers
        ws.row_dimensions[excel_row].height = 16
        for col, lbl, ha in [(1, "MARKET / TYPE", "left"),
                              (2, "SPEND",         "center"),
                              (3, "GRPs",          "center")]:
            c = ws.cell(excel_row, col); c.value = lbl
            c.font = Font(name="Calibri", bold=True, size=9, color=WHITE)
            c.fill = PatternFill("solid", fgColor=NAVY)
            c.alignment = Alignment(horizontal=ha, vertical="center",
                                    indent=1 if ha == "left" else 0)
            c.border = Border(left=thin, right=thin,
                              top=Side(style="thin", color="AAAAAA"),
                              bottom=Side(style="thin", color="AAAAAA"))
        excel_row += 1

        # Market/type rows
        cand_sum_rows = []
        for mi, mkt in enumerate(cd["mkt_order"]):
            md = cd["mkts"][mkt]; alt_bg = alt1 if mi % 2 == 0 else alt2
            for typ in md["type_order"]:
                td = md["types"][typ]
                if skip_empty and not td[spend_key]: continue
                ws.row_dimensions[excel_row].height = 15
                c = ws.cell(excel_row, 1); c.value = f"{mkt} — {typ}"
                c.font = Font(name="Calibri", size=9, color=TEXT)
                c.fill = PatternFill("solid", fgColor=alt_bg)
                c.alignment = Alignment(horizontal="left", vertical="center", indent=2)
                c.border = thin_b
                # Spend: cross-sheet formula referencing mkt_subtotal row in main tab
                spend_cell = ws.cell(excel_row, 2)
                spend_val = None
                if main_tab_row_index is not None:
                    main_row = main_tab_row_index.get(("mkt_subtotal", cand, mkt, typ))
                    if main_row:
                        spend_val = spend_ref(main_row, week_idx)
                spend_cell.value = spend_val if spend_val else (td[spend_key] or None)
                spend_cell.font = Font(name="Calibri", size=9, color=TEXT)
                spend_cell.fill = PatternFill("solid", fgColor=alt_bg)
                spend_cell.number_format = "$#,##0"
                spend_cell.alignment = Alignment(horizontal="right", vertical="center")
                spend_cell.border = thin_b
                # GRP: cross-sheet formula for Broadcast, blank for Cable/Radio
                grp_cell = ws.cell(excel_row, 3)
                grp_val = None
                if typ == "Broadcast" and main_tab_row_index is not None:
                    main_row = main_tab_row_index.get(("mkt_subtotal", cand, mkt, typ))
                    if main_row:
                        grp_val = grp_ref(main_row, week_idx)
                grp_cell.value = grp_val
                grp_cell.font = Font(name="Calibri", size=9, color=TEXT)
                grp_cell.fill = PatternFill("solid", fgColor=alt_bg)
                grp_cell.number_format = "#,##0"
                grp_cell.alignment = Alignment(horizontal="right", vertical="center")
                grp_cell.border = thin_b
                cand_sum_rows.append(excel_row); excel_row += 1

        # Candidate total
        ws.row_dimensions[excel_row].height = 15
        tot_brd = Border(top=Side(style="medium", color=WHITE),
                         bottom=Side(style="medium", color=WHITE),
                         left=thin, right=thin)
        c = ws.cell(excel_row, 1); c.value = f"{cand} — Total"
        c.font = Font(name="Calibri", bold=True, size=9, color=WHITE)
        c.fill = PatternFill("solid", fgColor=hdr_bg)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c.border = tot_brd
        # Spend total: cross-sheet reference to cand_total row in main tab,
        # falling back to SUM of data rows in this tab if not available.
        spend_tot = ws.cell(excel_row, 2)
        spend_tot_val = None
        if main_tab_row_index is not None:
            main_cand_row = main_tab_row_index.get(("cand_total", cand))
            if main_cand_row:
                spend_tot_val = spend_ref(main_cand_row, week_idx)
        if spend_tot_val is None:
            spend_refs = [f"B{r}" for r in cand_sum_rows]
            spend_tot_val = f"=SUM({','.join(spend_refs)})" if spend_refs else None
        spend_tot.value = spend_tot_val
        spend_tot.font = Font(name="Calibri", bold=True, size=9, color=WHITE)
        spend_tot.fill = PatternFill("solid", fgColor=hdr_bg)
        spend_tot.number_format = "$#,##0"
        spend_tot.alignment = Alignment(horizontal="right", vertical="center")
        spend_tot.border = tot_brd
        # GRP total: cross-sheet reference to cand_total row in main tab
        grp_tot = ws.cell(excel_row, 3)
        grp_tot_val = None
        if main_tab_row_index is not None:
            main_cand_row = main_tab_row_index.get(("cand_total", cand))
            if main_cand_row:
                grp_tot_val = grp_ref(main_cand_row, week_idx)
        if grp_tot_val is None:
            # Fallback: sum the GRP cells in this tab
            grp_refs = [f"C{r}" for r in cand_sum_rows]
            grp_tot_val = f"=SUM({','.join(grp_refs)})" if grp_refs else None
        grp_tot.value = grp_tot_val
        grp_tot.font = Font(name="Calibri", bold=True, size=9, color=WHITE)
        grp_tot.fill = PatternFill("solid", fgColor=hdr_bg)
        grp_tot.number_format = "#,##0"
        grp_tot.alignment = Alignment(horizontal="right", vertical="center")
        grp_tot.border = tot_brd
        excel_row += 2


# ══════════════════════════════════════════════════════════════════════════════
# STEP 8 — Placeholder tab when current week has no data
# ══════════════════════════════════════════════════════════════════════════════

def build_no_data_week_tab(wb, tab_name, title_text):
    if tab_name in wb.sheetnames: del wb[tab_name]
    ws = wb.create_sheet(tab_name)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 50
    ws.row_dimensions[1].height = 24
    ws.merge_cells("A1:C1")
    c = ws.cell(1, 1); c.value = title_text
    c.font = Font(name="Calibri", bold=True, size=12, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.border = Border(bottom=Side(style="medium", color=RED))
    for col in [2, 3]: ws.cell(1, col).fill = PatternFill("solid", fgColor=NAVY)
    ws.row_dimensions[2].height = 16
    c2 = ws.cell(2, 1)
    c2.value = "No spending data available for this week."
    c2.font = Font(name="Calibri", italic=True, size=10, color=DARK_GRAY)
    c2.fill = PatternFill("solid", fgColor=LIGHT_GRAY)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)


# ══════════════════════════════════════════════════════════════════════════════
# STEP 9 — CPP Input tab
#           Table 1: committee classification (Candidate / Issue Group)
#           Table 2: CPP grid (market × week, one row each for Candidate/Issue)
# ══════════════════════════════════════════════════════════════════════════════

CPP_TAB   = "CPP Inputs"
CPP_DEFAULT_CAND  = 67    # placeholder CPP for candidate committees
CPP_DEFAULT_ISSUE = 267   # placeholder CPP for issue groups

# Named-range prefixes used to build Excel cross-sheet lookup formulas.
# Kept short so generated formula strings stay readable.
NR_CLASS  = "cpp_class"   # single-column range: committee classifications
NR_GRID   = "cpp_grid"    # body of the CPP grid (no headers)
NR_MKT    = "cpp_mkts"    # market-name column of the grid
NR_WK     = "cpp_wks"     # week-header row of the grid


# ══════════════════════════════════════════════════════════════════════════════
# STEP 9a — Observed CPP tab
#            Broadcast CPP (Spend ÷ GRP) at the market level, week-over-week,
#            grouped by Party > (Candidates then Issue Groups) > Market.
#            Derives CPP directly from AdImpact source GRPs — the inverse of
#            the CPP Inputs tab which calculates GRPs from a staff-entered CPP.
# ══════════════════════════════════════════════════════════════════════════════

def _parse_observed_cpp(source_file):
    """
    Parse the AdImpact source file and return broadcast spend + GRP aggregated
    at the market level (summing all stations within a market per week).

    Returns:
        week_dates        — list of all week date strings from row 1
        active_week_idxs  — sorted list of week indices with any broadcast data
        data              — dict {(party, cand, mkt): {wi: [spend, grp]}}
        party_order       — parties in source appearance order
        party_cand_order  — dict {party: (candidates_list, issue_groups_list)}
        mkt_order         — dict {(party, cand): [mkt, ...]}
    """
    src = pd.read_excel(source_file, header=None)

    week_dates = []
    for i in range(8, src.shape[1], 3):
        v = src.iloc[0, i]
        if pd.notna(v): week_dates.append(str(v))
        else: break

    cur_p = cur_c = cur_m = cur_t = None
    data       = {}   # (party, cand, mkt) -> {wi: [spend, grp]}
    party_order = []
    cand_order  = {}  # party -> [cand, ...]
    mkt_order   = {}  # (party, cand) -> [mkt, ...]

    for si in range(2, len(src)):
        row = src.iloc[si]
        c0, c1, c2, c3 = row[0], row[1], row[2], row[3]
        ig = pd.notna(c0) and str(c0).strip() == "Grand Total"
        ip = (not ig) and pd.notna(c1) and str(c1).strip() == "Party Total"
        if pd.notna(c0) and not ig: cur_p = str(c0).strip()
        if pd.notna(c1) and not ip: cur_c = str(c1).strip()
        if pd.notna(c2) and str(c2).strip() not in ("Total", ""): cur_m = str(c2).strip()
        if pd.notna(c3) and str(c3).strip() not in ("Total", ""): cur_t = str(c3).strip()
        if cur_t != "Broadcast" or ig or ip: continue

        if cur_p not in party_order: party_order.append(cur_p)
        if cur_p not in cand_order:  cand_order[cur_p] = []
        if cur_c not in cand_order[cur_p]: cand_order[cur_p].append(cur_c)

        pc = (cur_p, cur_c)
        if pc not in mkt_order: mkt_order[pc] = []
        if cur_m not in mkt_order[pc]: mkt_order[pc].append(cur_m)

        key = (cur_p, cur_c, cur_m)
        if key not in data: data[key] = {}
        for wi in range(len(week_dates)):
            s = row[8 + wi * 3]
            g = row[9 + wi * 3]
            sv = float(s) if pd.notna(s) and s != 0 else 0.0
            gv = float(g) if pd.notna(g) and g != 0 else 0.0
            if sv or gv:
                if wi not in data[key]: data[key][wi] = [0.0, 0.0]
                data[key][wi][0] += sv
                data[key][wi][1] += gv

    active = set()
    for wk_dict in data.values():
        active.update(wk_dict.keys())
    active_week_idxs = sorted(active)

    # Split each party's advertisers: Candidates (" for " signal) vs Issue Groups
    party_cand_order = {}
    for party in party_order:
        cands  = [c for c in cand_order[party] if " for " in c.lower()]
        issues = [c for c in cand_order[party] if " for " not in c.lower()]
        party_cand_order[party] = (cands, issues)

    return week_dates, active_week_idxs, data, party_order, party_cand_order, mkt_order


def build_observed_cpp_tab(wb, source_file):
    """
    Builds the 'Observed CPP' tab: Spend ÷ GRP = CPP at the broadcast market
    level, week-over-week. Grouped by Party > (Candidates then Issue Groups) >
    Market. Only weeks with any broadcast data across all advertisers are shown.

    This is the inverse of the CPP Inputs tab: rather than deriving GRPs from
    a staff-entered CPP assumption, it derives CPP from the raw AdImpact GRPs.
    Useful for calibrating the CPP Input values and tracking market CPP trends.
    """
    week_dates, active_wis, data, party_order, party_cand_order, mkt_order = \
        _parse_observed_cpp(source_file)

    TAB_NAME = "Observed CPP"
    if TAB_NAME in wb.sheetnames: del wb[TAB_NAME]
    ws = wb.create_sheet(TAB_NAME)
    ws.sheet_view.showGridLines = False

    n_weeks      = len(active_wis)
    active_dates = [week_dates[wi] for wi in active_wis]
    LAST_COL     = 1 + n_weeks

    # Column widths
    ws.column_dimensions["A"].width = 40
    for i in range(n_weeks):
        ws.column_dimensions[get_column_letter(2 + i)].width = 13

    navy_fill = PatternFill("solid", fgColor=NAVY)
    lg_fill   = PatternFill("solid", fgColor=LIGHT_GRAY)
    red_btm   = Side(style="medium", color=RED)

    def _hdr(cell, val, bg=NAVY, fc=WHITE, bold=True, size=9,
             halign="center", wrap=True):
        cell.value = val
        cell.font  = Font(name="Calibri", bold=bold, size=size, color=fc)
        cell.fill  = PatternFill("solid", fgColor=bg)
        cell.alignment = Alignment(horizontal=halign, vertical="center",
                                   indent=1 if halign == "left" else 0,
                                   wrap_text=wrap)
        cell.border = Border(right=Side(style="thin", color="2D4270"),
                             bottom=red_btm)

    def _dcell(cell, val, bg=LIGHT_GRAY, fc=TEXT, bold=False, fmt="$#,##0"):
        cell.value = val
        cell.font  = Font(name="Calibri", bold=bold, size=9, color=fc)
        cell.fill  = PatternFill("solid", fgColor=bg)
        cell.number_format = fmt
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.border = thin_b

    # ── Row 1: tab title ──────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 24
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=LAST_COL)
    c = ws.cell(1, 1)
    c.value = "OBSERVED BROADCAST CPP  —  Spend ÷ GRP by Market"
    c.font  = Font(name="Calibri", bold=True, size=13, color=WHITE)
    c.fill  = navy_fill
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.border = Border(bottom=red_btm)
    for col in range(2, LAST_COL + 1):
        ws.cell(1, col).fill = navy_fill
        ws.cell(1, col).border = Border(bottom=red_btm)

    # ── Row 2: methodology note ───────────────────────────────────────────────
    ws.row_dimensions[2].height = 13
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=LAST_COL)
    c2 = ws.cell(2, 1)
    c2.value = (
        "CPP derived from AdImpact source data (Broadcast only).  "
        "Market-level aggregate: total spend \u00f7 total GRPs per week.  "
        "Blank = no broadcast activity that week."
    )
    c2.font  = Font(name="Calibri", italic=True, size=8, color=DARK_GRAY)
    c2.fill  = lg_fill
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # ── Row 3: week date column headers ───────────────────────────────────────
    ws.row_dimensions[3].height = 30
    _hdr(ws.cell(3, 1), "ADVERTISER  /  MARKET", halign="left", size=9)
    for i, d in enumerate(active_dates):
        _hdr(ws.cell(3, 2 + i), d, size=8)

    excel_row = 4

    # Party display order: Democrat first, then Republican, Independent, others
    display_party_order = []
    for p in ["Democrat", "Republican", "Independent"]:
        if p in party_order: display_party_order.append(p)
    for p in party_order:
        if p not in display_party_order: display_party_order.append(p)

    for party in display_party_order:
        cands, issues = party_cand_order[party]
        hdr_bg   = PARTY_HDR.get(party, NAVY)
        alt1, alt2 = PARTY_ALT.get(party, (LIGHT_GRAY, LIGHT_GRAY))

        all_groups = []
        if cands:  all_groups.append(("CANDIDATES",   cands))
        if issues: all_groups.append(("ISSUE GROUPS", issues))

        for group_label, advertiser_list in all_groups:
            # ── Party + group section banner ──────────────────────────────────
            ws.row_dimensions[excel_row].height = 19
            ws.merge_cells(start_row=excel_row, start_column=1,
                           end_row=excel_row, end_column=LAST_COL)
            c = ws.cell(excel_row, 1)
            c.value = f"{party.upper()}  \u2014  {group_label}"
            c.font  = Font(name="Calibri", bold=True, size=10, color=WHITE)
            c.fill  = PatternFill("solid", fgColor=hdr_bg)
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            c.border = Border(bottom=Side(style="medium", color=WHITE))
            for col in range(2, LAST_COL + 1):
                ws.cell(excel_row, col).fill = PatternFill("solid", fgColor=hdr_bg)
            excel_row += 1

            for cand in advertiser_list:
                # ── Advertiser name sub-header ────────────────────────────────
                ws.row_dimensions[excel_row].height = 17
                ws.merge_cells(start_row=excel_row, start_column=1,
                               end_row=excel_row, end_column=LAST_COL)
                c = ws.cell(excel_row, 1)
                c.value = cand
                c.font  = Font(name="Calibri", bold=True, size=9, color=WHITE)
                c.fill  = PatternFill("solid", fgColor=hdr_bg)
                c.alignment = Alignment(horizontal="left", vertical="center", indent=2)
                c.border = Border(top=Side(style="thin", color="FFFFFF"),
                                  bottom=Side(style="thin", color="00000033"))
                for col in range(2, LAST_COL + 1):
                    ws.cell(excel_row, col).fill = PatternFill("solid", fgColor=hdr_bg)
                excel_row += 1

                # ── Market rows ───────────────────────────────────────────────
                mkts = mkt_order.get((party, cand), [])
                for mi, mkt in enumerate(mkts):
                    wk_dict = data.get((party, cand, mkt), {})
                    alt_bg  = alt1 if mi % 2 == 0 else alt2

                    ws.row_dimensions[excel_row].height = 15
                    lbl = ws.cell(excel_row, 1)
                    lbl.value = mkt
                    lbl.font  = Font(name="Calibri", size=9, color=TEXT)
                    lbl.fill  = PatternFill("solid", fgColor=alt_bg)
                    lbl.alignment = Alignment(horizontal="left", vertical="center", indent=3)
                    lbl.border = thin_b

                    for i, wi in enumerate(active_wis):
                        cell = ws.cell(excel_row, 2 + i)
                        if wi in wk_dict:
                            s, g = wk_dict[wi]
                            cpp = round(s / g) if g else None
                        else:
                            cpp = None
                        _dcell(cell, cpp, bg=alt_bg)
                    excel_row += 1

                # Thin spacer between advertisers
                ws.row_dimensions[excel_row].height = 5
                for col in range(1, LAST_COL + 1):
                    ws.cell(excel_row, col).fill = PatternFill("solid", fgColor=SPACER)
                excel_row += 1

        # Thicker spacer between parties
        ws.row_dimensions[excel_row].height = 8
        for col in range(1, LAST_COL + 1):
            ws.cell(excel_row, col).fill = PatternFill("solid", fgColor="D0D0D0")
        excel_row += 1

    # Footer
    ws.row_dimensions[excel_row].height = 16
    ws.merge_cells(start_row=excel_row, start_column=1,
                   end_row=excel_row, end_column=LAST_COL)
    c = ws.cell(excel_row, 1)
    c.value = "Report prepared by GPS Impact  |  Confidential  |  Source: AdImpact broadcast data"
    c.font  = Font(name="Calibri", italic=True, size=8, color=DARK_GRAY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.fill  = lg_fill
    c.border = Border(top=Side(style="thin", color="D1D5DB"))

    ws.freeze_panes = "B4"
    ws.print_title_rows = "1:3"
    ws.page_setup.orientation = "landscape"


def read_existing_cpp_inputs(output_file):
    """
    If output_file already exists and contains a CPP Inputs tab, read back
    whatever staff has entered so it can be preserved on the next run.

    Returns (saved_classifications, saved_cpp) where:
        saved_classifications : {committee_name: "Candidate" | "Issue Group"}
            Only entries whose value differs from the auto-classification are
            meaningful, but we capture everything so overrides are never lost.

        saved_cpp : {(market_label, row_label, week_date_str): numeric_value}
            market_label  — e.g. "Nashville"
            row_label     — "Candidate CPP" or "Issue Group CPP"
            week_date_str — verbatim date string from the column header,
                            e.g. "May 27, 2026"
            numeric_value — the integer/float staff entered (or the default
                            if they haven't changed it yet)

    Keys by week *date string* (not column index) so values survive when
    new weeks are prepended or appended and columns shift positions.

    Returns ({}, {}) if the file doesn't exist or has no CPP Inputs tab.
    """
    if not os.path.exists(output_file):
        return {}, {}

    try:
        from openpyxl import load_workbook as _load_wb
        wb_prev = _load_wb(output_file, read_only=True, data_only=True)
    except Exception:
        return {}, {}

    if CPP_TAB not in wb_prev.sheetnames:
        wb_prev.close()
        return {}, {}

    ws = wb_prev[CPP_TAB]
    saved_cls = {}
    saved_cpp = {}

    # ── Table 1: read classifications ──────────────────────────────────────
    # Layout: row 1 = merged header, row 2 = column labels,
    #         rows 3..N = (committee_name, classification)
    # We stop when col A is empty (end of the table).
    T1_DATA_START = 3
    for row in ws.iter_rows(min_row=T1_DATA_START, max_col=2, values_only=True):
        name, cls = row
        if not name:
            break
        name = str(name).strip()
        if cls:
            saved_cls[name] = str(cls).strip()

    # ── Table 2: read CPP grid ─────────────────────────────────────────────
    # We need to find the header row that contains week date strings so we
    # can map column → week_date.  The header row is the one where col A
    # contains "MARKET  /  TYPE" (exact match to what we write).
    # Col B is a spacer; week dates start at col C (index 3, 1-based).
    #
    # Data rows follow immediately: each row's col A encodes
    # "<market>  —  <row_label>" (two em-dashes / spaces as written).

    hdr_row_num = None
    for r in ws.iter_rows(min_row=1, max_col=1, values_only=True):
        val = r[0]
        if val and str(val).strip() == "MARKET  /  TYPE":
            # iter_rows gives us tuples; we need the actual row number.
            # Re-scan with row numbers to find it.
            break

    for ri, row in enumerate(ws.iter_rows(min_row=1, max_col=1), start=1):
        val = row[0].value
        if val and str(val).strip() == "MARKET  /  TYPE":
            hdr_row_num = ri
            break

    if hdr_row_num is None:
        wb_prev.close()
        return saved_cls, saved_cpp

    # Read the week-date headers from that row (cols C onward)
    hdr_row_cells = list(ws.iter_rows(
        min_row=hdr_row_num, max_row=hdr_row_num,
        min_col=3, values_only=True
    ))[0]
    week_col_dates = []   # [(col_index_0based, week_date_str), ...]
    for ci, val in enumerate(hdr_row_cells):
        # SEGOVIA-LOCAL: Segovia round-trips this workbook through Google
        # Sheets (xlsx -> Sheets import -> xlsx export), which can coerce the
        # week-date header strings into date-typed cells. Normalize datetimes
        # back to the exact string shape build_cpp_input_tab writes
        # ("May 27, 2026") so saved_cpp keys keep matching.
        if isinstance(val, datetime):
            week_col_dates.append((ci, f"{val:%B} {val.day}, {val.year}"))
        elif val and str(val).strip():
            week_col_dates.append((ci, str(val).strip()))

    if not week_col_dates:
        wb_prev.close()
        return saved_cls, saved_cpp

    # Read data rows: stop when col A is empty or we hit another section banner
    for row in ws.iter_rows(
        min_row=hdr_row_num + 1,
        min_col=1, max_col=3 + len(week_col_dates),
        values_only=True
    ):
        label_cell = row[0]
        if not label_cell:
            continue
        label_str = str(label_cell).strip()
        # Each data row label looks like "Nashville  —  Candidate CPP"
        # We split on the last occurrence of "  —  " to get market + row_label.
        sep = "  \u2014  "   # two spaces + em-dash + two spaces (what _cell writes)
        if sep not in label_str:
            continue
        market_part, row_label_part = label_str.rsplit(sep, 1)
        market_part   = market_part.strip()
        row_label_part = row_label_part.strip()
        if row_label_part not in ("Candidate CPP", "Issue Group CPP"):
            continue
        # cols: index 0 = col A (label), 1 = col B (spacer), 2+ = week values
        for ci, week_date_str in week_col_dates:
            cell_val = row[2 + ci]   # +2 because row[0]=A, row[1]=B, row[2]=first week col
            if cell_val is not None:
                try:
                    saved_cpp[(market_part, row_label_part, week_date_str)] = float(cell_val)
                except (TypeError, ValueError):
                    pass

    wb_prev.close()
    return saved_cls, saved_cpp


def build_cpp_input_tab(wb, cand_order, classifications, markets, week_dates,
                        saved_classifications=None, saved_cpp=None):
    """
    Builds the 'CPP Inputs' sheet with two tables:

    Table 1 — Committee Classification (rows 2..N+1, cols A-B)
        A: committee name  B: 'Candidate' | 'Issue Group'  (data-validation dropdown)

    Table 2 — CPP Grid  (starts ~3 rows below Table 1)
        Row header:  week dates across columns C, D, E …
        Data rows:   one 'Candidate CPP' + one 'Issue Group CPP' per market
        Candidate rows pre-filled with $67; Issue Group rows pre-filled with $267.

    saved_classifications : dict from read_existing_cpp_inputs() — staff overrides
        to the auto-classification. Preserved as-is; new committees get the
        auto-classification default.

    saved_cpp : dict from read_existing_cpp_inputs() — keyed by
        (market, row_label, week_date_str). When a cell exists in this dict,
        its saved value is used instead of the $67/$267 placeholder. New
        markets and new week columns default to the placeholder.

    Returns cpp_info dict consumed by build_main_tab for formula generation:
        {
          "tab":        sheet name,
          "class_col":  Excel col letter for classification values (col B),
          "class_row_start": first data row of Table 1,
          "name_col":   Excel col letter for committee names (col A),
          "grid_row_start": first data row of Table 2 (Candidate CPP for mkt[0]),
          "grid_col_start": col index (1-based) of first week in Table 2,
          "markets":    ordered list of markets,
          "week_dates": ordered list of week date strings,
        }
    """
    if saved_classifications is None:
        saved_classifications = {}
    if saved_cpp is None:
        saved_cpp = {}
    if CPP_TAB in wb.sheetnames:
        del wb[CPP_TAB]
    ws = wb.create_sheet(CPP_TAB)
    ws.sheet_view.showGridLines = False

    # ── column widths ──────────────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 32   # committee names / market labels
    ws.column_dimensions["B"].width = 16   # classification / (spacer col for grid)
    for i, _ in enumerate(week_dates):
        ws.column_dimensions[get_column_letter(3 + i)].width = 14

    navy_fill  = PatternFill("solid", fgColor=NAVY)
    teal_fill  = PatternFill("solid", fgColor="C8E6E4")
    cand_fill  = PatternFill("solid", fgColor="D4EDE6")   # green-teal tint — politically neutral
    issue_fill = PatternFill("solid", fgColor="FDF3DC")   # amber tint — politically neutral
    input_fill = PatternFill("solid", fgColor="FFFDE7")                 # pale yellow = editable
    hdr_border = Border(bottom=Side(style="medium", color=RED))
    cell_brd   = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _hdr(cell, val, fill=None, fc=WHITE, bold=True, size=10, halign="left"):
        cell.value = val
        cell.font  = Font(name="Calibri", bold=bold, size=size, color=fc)
        cell.fill  = fill or navy_fill
        cell.alignment = Alignment(horizontal=halign, vertical="center",
                                   indent=1 if halign == "left" else 0,
                                   wrap_text=True)
        cell.border = hdr_border

    def _cell(cell, val, fill=None, fc=TEXT, bold=False, fmt="@", halign="left"):
        cell.value = val
        cell.font  = Font(name="Calibri", bold=bold, size=9, color=fc)
        cell.fill  = fill or PatternFill("solid", fgColor=LIGHT_GRAY)
        cell.number_format = fmt
        cell.alignment = Alignment(horizontal=halign, vertical="center",
                                   indent=1 if halign == "left" else 0)
        cell.border = cell_brd

    # ══ TABLE 1 — Committee Classification ════════════════════════════════════
    ws.row_dimensions[1].height = 22
    ws.merge_cells("A1:B1")
    _hdr(ws["A1"], "TABLE 1 — COMMITTEE CLASSIFICATION")
    ws["B1"].fill = navy_fill

    ws.row_dimensions[2].height = 16
    _hdr(ws["A2"], "COMMITTEE / CANDIDATE", size=9)
    _hdr(ws["B2"], "TYPE", size=9, halign="center")

    T1_DATA_START = 3
    for idx, name in enumerate(cand_order):
        r = T1_DATA_START + idx
        ws.row_dimensions[r].height = 15
        # Prefer a saved staff override; fall back to auto-classification.
        cls = saved_classifications.get(name) or classifications.get(name, "Issue Group")
        bg  = cand_fill if cls == "Candidate" else issue_fill
        _cell(ws.cell(r, 1), name, fill=bg)
        c = ws.cell(r, 2)
        _cell(c, cls, fill=input_fill, halign="center")
        # Data-validation dropdown
        from openpyxl.worksheet.datavalidation import DataValidation
        dv = DataValidation(type="list", formula1='"Candidate,Issue Group"',
                            allow_blank=False, showDropDown=False)
        dv.sqref = f"B{r}"
        ws.add_data_validation(dv)

    T1_LAST_ROW = T1_DATA_START + len(cand_order) - 1

    # ══ TABLE 2 — CPP Grid ════════════════════════════════════════════════════
    T2_START = T1_LAST_ROW + 3   # two blank rows between tables

    ws.row_dimensions[T2_START].height = 22
    # Title spanning all columns
    t2_last_col = get_column_letter(2 + len(week_dates))
    ws.merge_cells(f"A{T2_START}:{t2_last_col}{T2_START}")
    _hdr(ws[f"A{T2_START}"], "TABLE 2 — CPP INPUT GRID  (Broadcast Only)")
    for c in range(2, 3 + len(week_dates)):
        ws.cell(T2_START, c).fill = navy_fill

    # Sub-header: instructions
    ws.row_dimensions[T2_START + 1].height = 14
    ws.merge_cells(f"A{T2_START+1}:{t2_last_col}{T2_START+1}")
    instr = ws.cell(T2_START + 1, 1)
    instr.value = "Fill in CPP ($) per market per week. Candidate and Issue Group rows are separate."
    instr.font  = Font(name="Calibri", italic=True, size=8, color=DARK_GRAY)
    instr.fill  = PatternFill("solid", fgColor=LIGHT_GRAY)
    instr.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # Column headers row: blank label col, then week dates
    HDR_ROW = T2_START + 2
    ws.row_dimensions[HDR_ROW].height = 18
    _hdr(ws.cell(HDR_ROW, 1), "MARKET  /  TYPE", size=9)
    _hdr(ws.cell(HDR_ROW, 2), "", size=9)   # spacer
    for wi, wd in enumerate(week_dates):
        _hdr(ws.cell(HDR_ROW, 3 + wi), wd, size=8, halign="center")

    # Data rows: two per market (Candidate CPP, Issue Group CPP)
    GRID_DATA_START = HDR_ROW + 1
    grid_row = GRID_DATA_START
    for mkt in markets:
        for label, fill in [("Candidate CPP", cand_fill), ("Issue Group CPP", issue_fill)]:
            ws.row_dimensions[grid_row].height = 15
            _cell(ws.cell(grid_row, 1), f"{mkt}  —  {label}", fill=fill, bold=True)
            _cell(ws.cell(grid_row, 2), "", fill=fill)
            cpp_default = CPP_DEFAULT_CAND if label == "Candidate CPP" else CPP_DEFAULT_ISSUE
            for wi, wd in enumerate(week_dates):
                c = ws.cell(grid_row, 3 + wi)
                # Use saved value if staff already entered one for this
                # market + row type + week; otherwise fall back to placeholder.
                saved_val = saved_cpp.get((mkt, label, wd))
                cpp_val = int(saved_val) if saved_val is not None else cpp_default
                _cell(c, cpp_val, fill=input_fill, fmt="$#,##0", halign="right")
            # SEGOVIA-LOCAL: the 061126 upstream drop duplicated this
            # increment, leaving the grid stride-2 while build_main_tab's
            # formulas assume stride-1 (grid_row_start + mkt_idx*2). Fixed
            # here; flagged upstream.
            grid_row += 1

    return {
        "tab":             CPP_TAB,
        "name_col":        "A",
        "class_col":       "B",
        "class_row_start": T1_DATA_START,
        "cand_order":      list(cand_order),
        "grid_row_start":  GRID_DATA_START,
        "grid_col_start":  3,          # 1-based column index of first week in grid
        "markets":         list(markets),
        "week_dates":      list(week_dates),
    }


def _cpp_lookup_formula(cpp_info, candidate, market, week_idx):
    """
    Returns an Excel formula string that looks up the correct CPP from the
    CPP Inputs tab for a given candidate + market + week.

    Logic (all evaluated inside Excel, no Python branching at report-read time):
        1. Find the candidate's row in Table 1 → read its classification
        2. Determine the grid row offset: Candidate CPP = row 0, Issue Group = row 1
           within each market's pair of rows
        3. Return the CPP cell reference from Table 2

    Since the grid has exactly 2 rows per market (Candidate CPP then Issue Group CPP),
    the absolute grid row = grid_row_start + market_idx*2 + (0 if Candidate else 1)
    We encode this as an Excel IF on the classification cell.
    """
    tab       = cpp_info["tab"]
    t         = f"'{tab}'"   # quoted sheet name for cross-sheet refs

    # Table 1: find the row for this candidate
    try:
        name_row = cpp_info["class_row_start"] + cpp_info["cand_order"].index(candidate)
    except ValueError:
        return None   # candidate not in CPP tab — shouldn't happen

    class_cell = f"{t}!{cpp_info['class_col']}{name_row}"

    # Table 2: rows for this market
    try:
        mkt_idx = cpp_info["markets"].index(market)
    except ValueError:
        return None

    cand_row  = cpp_info["grid_row_start"] + mkt_idx * 2        # Candidate CPP row
    issue_row = cpp_info["grid_row_start"] + mkt_idx * 2 + 1    # Issue Group CPP row
    wk_col    = get_column_letter(cpp_info["grid_col_start"] + week_idx)

    cand_ref  = f"{t}!{wk_col}{cand_row}"
    issue_ref = f"{t}!{wk_col}{issue_row}"

    return f'=IF({class_cell}="Candidate",{cand_ref},{issue_ref})'


# ══════════════════════════════════════════════════════════════════════════════
# PUBLIC API — used by cli.py (and the Go pyrunner that shells out to it)
# ══════════════════════════════════════════════════════════════════════════════

class InvalidSourceError(Exception):
    """The input is not a usable AdImpact xlsx (unreadable, wrong shape)."""


class NoCurrentWeekError(Exception):
    """Row 1 of the source contains no parseable week date in the expected
    column layout (every 3 columns starting at column 8)."""


def _read_week_dates(source_file):
    try:
        src = pd.read_excel(source_file, header=None)
    except Exception as e:
        raise InvalidSourceError(f"cannot read xlsx: {e}") from e
    if src.shape[1] <= 8:
        raise InvalidSourceError(f"source has no week columns (column count={src.shape[1]})")
    week_dates = []
    for i in range(8, src.shape[1], 3):
        v = src.iloc[0, i]
        if pd.notna(v):
            week_dates.append(str(v))
        else:
            break
    if not week_dates:
        raise NoCurrentWeekError("no week dates found in source file row 1")
    return src, week_dates


def peek_current_week(source_file):
    _, week_dates = _read_week_dates(source_file)
    return week_dates[-1]


def build(source_file, output_file, current_week_date=None):
    src, week_dates_full = _read_week_dates(source_file)
    num_weeks_full = len(week_dates_full)

    if not current_week_date:
        current_week_date = _current_media_week()

    # Read back any CPP values and classification overrides staff entered in
    # the previous output file BEFORE we overwrite it. This preserves their
    # work across daily runs — only new markets / new weeks get placeholders.
    saved_classifications, saved_cpp = read_existing_cpp_inputs(output_file)

    start_idx, end_idx, current_idx = compute_week_range(
        src, num_weeks_full, week_dates_full, current_week_date
    )

    week_dates = week_dates_full[start_idx:end_idx + 1]
    num_weeks = len(week_dates)

    source_rows = load_source(src, num_weeks_full)
    for rd in source_rows:
        if "weeks" in rd:
            rd["weeks"] = rd["weeks"][start_idx:end_idx + 1]

    enriched = build_enriched(source_rows)

    # Derive ordered candidate + market lists from enriched data.
    # Done before workbook creation so cpp_info is ready for the single
    # build_main_tab call — avoids a double-build with stale merge state.
    cand_order_enriched = []
    markets_enriched = []
    for rd in enriched:
        if rd["row_type"] == "data":
            if rd["candidate"] not in cand_order_enriched:
                cand_order_enriched.append(rd["candidate"])
            if rd["type"] == "Broadcast" and rd["market"] not in markets_enriched:
                markets_enriched.append(rd["market"])

    classifications = classify_committees(cand_order_enriched)

    # Pre-compute cpp_info layout (row/col addresses) without a workbook.
    # build_cpp_input_tab will create the actual sheet; we just need the
    # address constants here so _cpp_lookup_formula can reference them.
    T1_DATA_START  = 3
    T1_LAST_ROW    = T1_DATA_START + len(cand_order_enriched) - 1
    T2_START       = T1_LAST_ROW + 3
    HDR_ROW        = T2_START + 2
    GRID_DATA_START = HDR_ROW + 1

    cpp_info = {
        "tab":             CPP_TAB,
        "name_col":        "A",
        "class_col":       "B",
        "class_row_start": T1_DATA_START,
        "cand_order":      cand_order_enriched,
        "grid_row_start":  GRID_DATA_START,
        "grid_col_start":  3,
        "markets":         markets_enriched,
        "week_dates":      week_dates,
    }

    wb = Workbook()
    main_tab_row_index = build_main_tab(
        wb, enriched, week_dates, num_weeks, cpp_info=cpp_info
    )

    agg_idx = current_idx if current_idx is not None else end_idx
    cand_order, cand_data = aggregate_for_summary(src, num_weeks_full, agg_idx)

    # week_idx for the "Week of" tab: index within the trimmed week_dates list.
    # current_idx is relative to week_dates_full; subtract start_idx to get the
    # position within the trimmed range that build_main_tab actually rendered.
    trimmed_current_idx = (current_idx - start_idx) if current_idx is not None else None

    build_summary_tab(
        wb, "Market Summary",
        spend_key="gt_spend", grp_key="gt_grp",
        title_text="Market Summary",
        cand_order=cand_order, cand_data=cand_data,
        skip_empty=False,
        main_tab_row_index=main_tab_row_index,
        week_idx=None,   # None = use GT_G (grand total GRP column)
    )

    if current_idx is not None:
        build_summary_tab(
            wb, f"Week of {current_week_date}",
            spend_key="wk_spend", grp_key="wk_grp",
            title_text=f"Week of {current_week_date}",
            cand_order=cand_order, cand_data=cand_data,
            skip_empty=True,
            main_tab_row_index=main_tab_row_index,
            week_idx=trimmed_current_idx,
        )
    else:
        build_no_data_week_tab(
            wb, f"Week of {current_week_date}",
            f"Week of {current_week_date}",
        )

    # CPP Input tab — built last so it appears as the 4th tab.
    # build_cpp_input_tab writes the actual sheet; cpp_info addresses already
    # match because they were computed from the same constants above.
    build_cpp_input_tab(
        wb,
        cand_order=cand_order_enriched,
        classifications=classifications,
        markets=markets_enriched,
        week_dates=week_dates,
        saved_classifications=saved_classifications,
        saved_cpp=saved_cpp,
    )

    # Observed CPP tab — 5th tab. Derives CPP from AdImpact source GRPs
    # (Spend ÷ GRP), the inverse of the CPP Inputs tab.
    build_observed_cpp_tab(wb, source_file)

    wb.save(output_file)
    return current_week_date


# ══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    print(f"  Source:       {SOURCE_FILE}")
    print(f"  Output:       {OUTPUT_FILE}")
    print(f"  Current week: {CURRENT_WEEK_DATE}")
    print()

    num_weeks_full, week_dates_full, current_idx, src = detect_layout(SOURCE_FILE, CURRENT_WEEK_DATE)
    start_idx, end_idx, _ = compute_week_range(src, num_weeks_full, week_dates_full, CURRENT_WEEK_DATE)

    week_dates = week_dates_full[start_idx:end_idx + 1]
    num_weeks  = len(week_dates)
    print(f"  Weeks shown:  {num_weeks} ({week_dates[0]} — {week_dates[-1]})")
    print(f"  Current week: {'Week ' + str(current_idx+1) + ' (' + week_dates_full[current_idx] + ')' if current_idx is not None else 'not in file — placeholder tab will be used'}")

    source_rows = load_source(src, num_weeks_full)
    for rd in source_rows:
        if "weeks" in rd:
            rd["weeks"] = rd["weeks"][start_idx:end_idx + 1]

    enriched = build_enriched(source_rows)

    wb = Workbook()
    build_main_tab(wb, enriched, week_dates, num_weeks)

    agg_idx = current_idx if current_idx is not None else end_idx
    cand_order, cand_data = aggregate_for_summary(src, num_weeks_full, agg_idx)

    build_summary_tab(
        wb, "Market Summary",
        spend_key="gt_spend", grp_key="gt_grp",
        title_text="Market Summary",
        cand_order=cand_order, cand_data=cand_data,
        skip_empty=False
    )

    if current_idx is not None:
        build_summary_tab(
            wb, f"Week of {CURRENT_WEEK_DATE}",
            spend_key="wk_spend", grp_key="wk_grp",
            title_text=f"Week of {CURRENT_WEEK_DATE}",
            cand_order=cand_order, cand_data=cand_data,
            skip_empty=True
        )
    else:
        build_no_data_week_tab(
            wb, f"Week of {CURRENT_WEEK_DATE}",
            f"Week of {CURRENT_WEEK_DATE}"
        )

    wb.save(OUTPUT_FILE)
    print(f"\nSaved: {OUTPUT_FILE}")
    print(f"Sheets: {[s.title for s in wb.worksheets]}")
