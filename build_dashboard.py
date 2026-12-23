"""
Service Operations Ticket Dashboard — project builder.

Creates a synthetic service-operations ticket dataset (no real company data),
injects common data-quality problems into a Raw_Data sheet, cleans them into a
Cleaned_Data sheet, and builds an Excel dashboard with live formulas + charts.

Run:  python3 build_dashboard.py
Needs: openpyxl  (pip install openpyxl)
Output: Service_Operations_Dashboard.xlsx  (in the same folder as this script)
"""

import random
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

random.seed(42)
OUT = Path(__file__).resolve().parent / "Service_Operations_Dashboard.xlsx"

# ---------------------------------------------------------------- data setup
CATEGORIES = ["Access", "Network", "Application", "Hardware", "Data/Report", "Account"]
CAT_WEIGHTS = [22, 20, 24, 12, 12, 10]
TEAM_FOR = {
    "Access": "Service Desk",
    "Network": "Network Ops",
    "Application": "App Support",
    "Hardware": "Field Support",
    "Data/Report": "Data Ops",
    "Account": "Service Desk",
}
PRIORITIES = ["Critical", "High", "Medium", "Low"]
PRI_WEIGHTS = [8, 27, 45, 20]
SLA_TARGET = {"Critical": 4, "High": 8, "Medium": 24, "Low": 48}
REGIONS = ["Bengaluru", "Hyderabad", "Pune", "Remote"]
# Some categories resolve slower -> more SLA breaches (a realistic pattern).
SLOWNESS = {"Access": 0.7, "Network": 1.5, "Application": 1.35,
            "Hardware": 1.1, "Data/Report": 0.9, "Account": 0.65}

START = datetime(2026, 9, 1)
END = datetime(2026, 11, 30, 18, 0)
N_TICKETS = 300


def make_tickets():
    tickets = []
    for i in range(1, N_TICKETS + 1):
        opened = START + timedelta(
            days=random.randint(0, (END - START).days),
            hours=random.randint(0, 9),
            minutes=random.choice([0, 15, 30, 45]),
        )
        category = random.choices(CATEGORIES, CAT_WEIGHTS)[0]
        priority = random.choices(PRIORITIES, PRI_WEIGHTS)[0]
        target = SLA_TARGET[priority]
        # Resolution time: mostly within target, sometimes well over.
        factor = random.lognormvariate(-0.55, 0.75) * SLOWNESS[category]
        resolution_hrs = max(0.5, round(target * factor, 1))
        closed = opened + timedelta(hours=resolution_hrs)

        # Recent tickets are more likely to still be open.
        age_days = (END - opened).days
        if age_days < 4 and random.random() < 0.45:
            status = random.choice(["Open", "In Progress"])
            closed = None
        elif age_days < 10 and random.random() < 0.15:
            status = "In Progress"
            closed = None
        else:
            status = "Closed tickets"

        sla_met = None
        if status == "Closed tickets":
            sla_met = resolution_hrs <= target
        escalated = "Yes" if (priority in ("Critical", "High") and random.random() < 0.30) \
            or random.random() < 0.05 else "No"

        csat = None
        if status == "Closed tickets" and random.random() < 0.72:
            base = 5 if sla_met else 3
            csat = max(1, min(5, base + random.choice([-1, 0, 0, 0, 1])))

        tickets.append({
            "id": f"TKT-{1000 + i}",
            "opened": opened,
            "closed": closed if status == "Closed tickets" else None,
            "category": category,
            "priority": priority,
            "status": status,
            "team": TEAM_FOR[category],
            "region": random.choice(REGIONS),
            "sla_target": target,
            "resolution_hrs": resolution_hrs if status == "Closed tickets" else None,
            "sla_met": sla_met,
            "escalated": escalated,
            "csat": csat,
            "flag": "",
        })
    tickets.sort(key=lambda t: t["opened"])
    return tickets


def inject_raw_mess(tickets):
    """Return (raw_rows, cleaned_tickets, issue_counts).

    Raw rows are dicts for the Raw_Data sheet with deliberate problems.
    Cleaned tickets carry flags where a value could not be trusted.
    """
    import copy
    cleaned = copy.deepcopy(tickets)
    raw = copy.deepcopy(tickets)
    issues = Counter()
    closed_idx = [i for i, t in enumerate(raw) if t["status"] == "Closed tickets"]
    random.shuffle(closed_idx)

    # 1) Inconsistent labels (case / extra spaces) — fixable by standardising.
    for i in random.sample(range(len(raw)), 14):
        field = random.choice(["category", "team", "status"])
        raw[i][field] = random.choice([
            raw[i][field].lower(), raw[i][field].upper(), f"  {raw[i][field]} ",
        ])
        issues["Inconsistent label (case/spaces) — standardised"] += 1

    # 2) Missing team — cleaned to "Unassigned" and flagged.
    for i in random.sample(range(len(raw)), 8):
        raw[i]["team"] = ""
        cleaned[i]["team"] = "Unassigned"
        cleaned[i]["flag"] = "Missing team in raw data"
        issues["Missing team — marked Unassigned"] += 1

    # 3) Missing priority — cannot assume; SLA target left blank, flagged.
    for i in random.sample(range(len(raw)), 7):
        raw[i]["priority"] = ""
        cleaned[i]["priority"] = "Not specified"
        cleaned[i]["sla_target"] = None
        cleaned[i]["sla_met"] = None
        cleaned[i]["flag"] = (cleaned[i]["flag"] + "; " if cleaned[i]["flag"] else "") \
            + "Missing priority — excluded from SLA"
        issues["Missing priority — excluded from SLA"] += 1

    # 4) Closed tickets with no close date — excluded from SLA, flagged.
    for i in closed_idx[:5]:
        raw[i]["closed"] = None
        cleaned[i]["closed"] = None
        cleaned[i]["resolution_hrs"] = None
        cleaned[i]["sla_met"] = None
        cleaned[i]["flag"] = (cleaned[i]["flag"] + "; " if cleaned[i]["flag"] else "") \
            + "Missing close date — excluded from SLA"
        issues["Closed ticket missing close date — excluded from SLA"] += 1

    # 5) Impossible dates (closed before opened) — flagged, excluded from SLA.
    for i in closed_idx[5:9]:
        bad_close = raw[i]["opened"] - timedelta(hours=random.randint(2, 20))
        raw[i]["closed"] = bad_close
        cleaned[i]["closed"] = bad_close
        cleaned[i]["resolution_hrs"] = None
        cleaned[i]["sla_met"] = None
        cleaned[i]["flag"] = (cleaned[i]["flag"] + "; " if cleaned[i]["flag"] else "") \
            + "Close date before open date — excluded from SLA"
        issues["Close date before open date — excluded from SLA"] += 1

    # 6) Duplicate rows appended at the end of the raw data.
    dupes = [copy.deepcopy(raw[i]) for i in random.sample(range(len(raw)), 6)]
    raw.extend(dupes)
    issues["Duplicate ticket rows — removed"] += 6

    return raw, cleaned, issues


# ------------------------------------------------------------------- styling
NAVY = "D9E2F3"
TEAL = "DDEBF7"
LIGHT = "FFFFFF"
WHITE = "FFFFFF"
GREY_TEXT = "595959"
thin = Side(style="thin", color="D9D9D9")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="262626")
SUB_FONT = Font(name="Calibri", size=10, color=GREY_TEXT)
HEAD_FONT = Font(name="Calibri", size=10, bold=True, color="262626")
BODY_FONT = Font(name="Calibri", size=10)
SMALL_FONT = Font(name="Calibri", size=9, color=GREY_TEXT)
KPI_LABEL = Font(name="Calibri", size=9, bold=True, color=GREY_TEXT)
KPI_VALUE = Font(name="Calibri", size=15, bold=True, color="262626")


def banner(ws, row, last_col, title, subtitle=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = TITLE_FONT
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 22
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1,
                       end_row=row + 1, end_column=last_col)
        c = ws.cell(row=row + 1, column=1, value=subtitle)
        c.font = SUB_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[row + 1].height = 18


def style_header_row(ws, row, ncols):
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        c.font = HEAD_FONT
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 32


# ------------------------------------------------------------------ workbook
def build():
    tickets = make_tickets()
    raw, cleaned, issues = inject_raw_mess(tickets)
    n = len(cleaned)
    last = n + 1  # last data row in Cleaned_Data (header is row 1)

    wb = Workbook()

    # ------------------------------------------------------------- Dashboard
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    widths = [18, 18, 18, 18, 18, 18, 18, 18]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    banner(ws, 1, 8, "Operations Ticket Dashboard",
           "Practice data - 300 tickets (Sep to Nov 2026). All numbers are formulas from the Cleaned Data sheet.")

    cd = "'Cleaned Data'"
    kpis = [
        ("Total tickets", f"=COUNTA({cd}!A2:A{last})", "0"),
        ("Open tickets", f'=COUNTIF({cd}!G2:G{last},"Open")+COUNTIF({cd}!G2:G{last},"In Progress")', "0"),
        ("Closed tickets", f'=COUNTIF({cd}!G2:G{last},"Closed tickets")', "0"),
        ("SLA met %",
         f'=IFERROR(COUNTIF({cd}!L2:L{last},"Yes")/'
         f'(COUNTIF({cd}!L2:L{last},"Yes")+COUNTIF({cd}!L2:L{last},"No")),"—")', "0.0%"),
        ("Avg resolution time (hrs)", f"=IFERROR(AVERAGE({cd}!K2:K{last}),\"—\")", "0.0"),
        ("Escalated %",
         f'=IFERROR(COUNTIF({cd}!M2:M{last},"Yes")/COUNTA({cd}!A2:A{last}),"—")', "0.0%"),
        ("Avg rating (CSAT)", f"=IFERROR(AVERAGE({cd}!N2:N{last}),\"—\")", "0.00"),
        ("Records with issue", f"=COUNTA({cd}!O2:O{last})", "0"),
    ]
    for i, (label, formula, fmt) in enumerate(kpis):
        col = i + 1
        lab = ws.cell(row=4, column=col, value=label)
        lab.font = KPI_LABEL
        lab.alignment = Alignment(horizontal="center", wrap_text=True, vertical="bottom")
        val = ws.cell(row=5, column=col, value=formula)
        val.font = KPI_VALUE
        val.number_format = fmt
        val.alignment = Alignment(horizontal="center", vertical="center")
        for r in (4, 5):
            c = ws.cell(row=r, column=col)
            c.fill = PatternFill("solid", fgColor=LIGHT)
            c.border = BORDER
    ws.row_dimensions[4].height = 26
    ws.row_dimensions[5].height = 30
    ws.merge_cells("A6:H6")
    note = ws.cell(row=6, column=1,
                   value="Note: SLA % is calculated only for tickets where priority and close date were available. "
                         "Problem records are marked in the last column of Cleaned Data.")
    note.font = SMALL_FONT
    note.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[6].height = 28

    # Summary tables (chart sources) starting row 24, below the charts.
    trow = 24
    ws.cell(row=trow - 1, column=1, value="Summary tables").font = \
        Font(name="Calibri", size=11, bold=True, color="262626")

    def summary_table(col, title, labels, formula_for):
        ws.cell(row=trow, column=col, value=title).font = HEAD_FONT
        ws.cell(row=trow, column=col).fill = PatternFill("solid", fgColor=TEAL)
        ws.cell(row=trow, column=col + 1, value="Tickets").font = HEAD_FONT
        ws.cell(row=trow, column=col + 1).fill = PatternFill("solid", fgColor=TEAL)
        for j, lab in enumerate(labels):
            r = trow + 1 + j
            lab_cell = ws.cell(row=r, column=col, value=lab)
            lab_cell.font = BODY_FONT
            lab_cell.alignment = Alignment(horizontal="left")
            lab_cell.border = BORDER
            c = ws.cell(row=r, column=col + 1, value=formula_for(lab))
            c.font = BODY_FONT
            c.number_format = "0"
            c.alignment = Alignment(horizontal="center")
            c.border = BORDER
        return trow + 1, trow + len(labels)

    cat_first, cat_last = summary_table(
        1, "Category", CATEGORIES,
        lambda lab: f'=COUNTIF({cd}!E2:E{last},"{lab}")')
    pri_first, pri_last = summary_table(
        3, "Priority", PRIORITIES + ["Not specified"],
        lambda lab: f'=COUNTIF({cd}!F2:F{last},"{lab}")')

    # Monthly table: tickets opened + SLA breaches
    months = ["2026-09", "2026-10", "2026-11"]
    ws.cell(row=trow, column=5, value="Month").font = HEAD_FONT
    ws.cell(row=trow, column=5).fill = PatternFill("solid", fgColor=TEAL)
    ws.cell(row=trow, column=6, value="Opened").font = HEAD_FONT
    ws.cell(row=trow, column=6).fill = PatternFill("solid", fgColor=TEAL)
    ws.cell(row=trow, column=7, value="SLA breaches").font = HEAD_FONT
    ws.cell(row=trow, column=7).fill = PatternFill("solid", fgColor=TEAL)
    for j, m in enumerate(months):
        r = trow + 1 + j
        for col, val in [(5, m),
                         (6, f'=COUNTIF({cd}!D2:D{last},"{m}")'),
                         (7, f'=COUNTIFS({cd}!D2:D{last},"{m}",{cd}!L2:L{last},"No")')]:
            c = ws.cell(row=r, column=col, value=val)
            c.font = BODY_FONT
            c.border = BORDER
            c.alignment = Alignment(horizontal="left" if col == 5 else "center")
    mon_first, mon_last = trow + 1, trow + len(months)

    # Team SLA table
    teams = ["Service Desk", "Network Ops", "App Support",
             "Field Support", "Data Ops", "Unassigned"]
    trow2 = trow + 8
    ws.cell(row=trow2 - 1, column=1, value="Team wise SLA").font = \
        Font(name="Calibri", size=11, bold=True, color="262626")
    for col, head in [(1, "Team"), (2, "SLA met"), (3, "SLA missed"), (4, "SLA %")]:
        c = ws.cell(row=trow2, column=col, value=head)
        c.font = HEAD_FONT
        c.fill = PatternFill("solid", fgColor=TEAL)
    for j, team in enumerate(teams):
        r = trow2 + 1 + j
        team_cell = ws.cell(row=r, column=1, value=team)
        team_cell.font = BODY_FONT
        team_cell.border = BORDER
        ws.cell(row=r, column=2,
                value=f'=COUNTIFS({cd}!H2:H{last},"{team}",{cd}!L2:L{last},"Yes")').font = BODY_FONT
        ws.cell(row=r, column=3,
                value=f'=COUNTIFS({cd}!H2:H{last},"{team}",{cd}!L2:L{last},"No")').font = BODY_FONT
        pct = ws.cell(row=r, column=4, value=f'=IFERROR(B{r}/(B{r}+C{r}),"—")')
        pct.font = BODY_FONT
        pct.number_format = "0.0%"
        for col in (2, 3, 4):
            c = ws.cell(row=r, column=col)
            c.alignment = Alignment(horizontal="center")
            c.border = BORDER
    team_first, team_last = trow2 + 1, trow2 + len(teams)

    # Charts
    def bar(title, data_ref, cat_ref, colour="0E7C7B"):
        ch = BarChart()
        ch.type = "col"
        ch.title = title
        ch.legend = None
        ch.height = 6.2
        ch.width = 11.5
        ch.add_data(data_ref, titles_from_data=False)
        ch.set_categories(cat_ref)
        ch.shape = 4
        ch.dataLabels = None
        return ch

    ws.add_chart(bar("Tickets by category",
                     Reference(ws, min_col=2, min_row=cat_first, max_row=cat_last),
                     Reference(ws, min_col=1, min_row=cat_first, max_row=cat_last)),
                 "A8")
    ws.add_chart(bar("Tickets by priority",
                     Reference(ws, min_col=4, min_row=pri_first, max_row=pri_last),
                     Reference(ws, min_col=3, min_row=pri_first, max_row=pri_last),
                     colour="1F3864"),
                 "E8")

    line = LineChart()
    line.title = "Monthly tickets and SLA breaches"
    line.height = 6.2
    line.width = 11.5
    line.add_data(Reference(ws, min_col=6, min_row=trow, max_row=mon_last),
                  titles_from_data=True)
    line.add_data(Reference(ws, min_col=7, min_row=trow, max_row=mon_last),
                  titles_from_data=True)
    line.set_categories(Reference(ws, min_col=5, min_row=mon_first, max_row=mon_last))
    line.series[0].smooth = False
    line.series[1].smooth = False
    ws.add_chart(line, "A39")

    ws.add_chart(bar("SLA % by Team",
                     Reference(ws, min_col=4, min_row=team_first, max_row=team_last),
                     Reference(ws, min_col=1, min_row=team_first, max_row=team_last),
                     colour="548235"),
                 "E39")
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:2"

    # ------------------------------------------------------------ Raw_Data
    raw_ws = wb.create_sheet("Raw Data")
    headers = ["Ticket ID", "Date Opened", "Date Closed", "Category", "Priority",
               "Status", "Team", "Region", "SLA Target (hrs)", "Escalated", "CSAT"]
    raw_ws.append(headers)
    for t in raw:
        raw_ws.append([t["id"], t["opened"], t["closed"], t["category"],
                       t["priority"], t["status"], t["team"], t["region"],
                       t["sla_target"], t["escalated"], t["csat"]])
    style_header_row(raw_ws, 1, len(headers))
    raw_ws.freeze_panes = "A2"
    raw_ws.auto_filter.ref = f"A1:K{len(raw) + 1}"
    for col, w in zip("ABCDEFGHIJK", [12, 18, 18, 16, 13, 14, 16, 13, 15, 11, 8]):
        raw_ws.column_dimensions[col].width = w
    for row in raw_ws.iter_rows(min_row=2, max_row=len(raw) + 1):
        row[1].number_format = "yyyy-mm-dd hh:mm"
        row[2].number_format = "yyyy-mm-dd hh:mm"

    # -------------------------------------------------------- Cleaned_Data
    cl = wb.create_sheet("Cleaned Data")
    headers = ["Ticket ID", "Date Opened", "Date Closed", "Month", "Category",
               "Priority", "Status", "Team", "Region", "SLA Target (hrs)",
               "Resolution (hrs)", "SLA Met", "Escalated", "CSAT (1-5)",
               "Issue / Note"]
    cl.append(headers)
    for idx, t in enumerate(cleaned, start=2):
        cl.append([
            t["id"], t["opened"], t["closed"],
            f'=TEXT(B{idx},"yyyy-mm")',
            t["category"], t["priority"], t["status"], t["team"], t["region"],
            t["sla_target"],
            f'=IF(OR(C{idx}="",C{idx}<B{idx}),"",ROUND((C{idx}-B{idx})*24,1))',
            f'=IF(OR(K{idx}="",J{idx}=""),"",IF(K{idx}<=J{idx},"Yes","No"))',
            t["escalated"], t["csat"], t["flag"] or None,
        ])
    style_header_row(cl, 1, len(headers))
    cl.freeze_panes = "A2"
    cl.auto_filter.ref = f"A1:O{last}"
    for col, w in zip("ABCDEFGHIJKLMNO",
                      [12, 18, 18, 10, 14, 14, 13, 15, 12, 14, 15, 9, 11, 10, 42]):
        cl.column_dimensions[col].width = w
    for row in cl.iter_rows(min_row=2, max_row=last):
        row[1].number_format = "yyyy-mm-dd hh:mm"
        row[2].number_format = "yyyy-mm-dd hh:mm"
        row[14].font = Font(name="Calibri", size=9, color="C00000")
    cl.conditional_formatting.add(
        f"L2:L{last}",
        CellIsRule(operator="equal", formula=['"No"'],
                   fill=PatternFill("solid", fgColor="FCE4E4"),
                   font=Font(color="C00000", bold=True)))
    cl.conditional_formatting.add(
        f"L2:L{last}",
        CellIsRule(operator="equal", formula=['"Yes"'],
                   fill=PatternFill("solid", fgColor="E2EFDA"),
                   font=Font(color="375623")))
    cl.conditional_formatting.add(
        f"F2:F{last}",
        FormulaRule(formula=[f'$F2="Critical"'],
                    fill=PatternFill("solid", fgColor="FCE4E4"),
                    font=Font(color="C00000", bold=True)))

    # ---------------------------------------------------- Data_Quality_Log
    dq = wb.create_sheet("Cleaning Notes")
    dq.column_dimensions["A"].width = 62
    dq.column_dimensions["B"].width = 14
    dq.column_dimensions["C"].width = 58
    banner(dq, 1, 3, "Cleaning Notes",
           "Problems I found in the raw data and what I did")
    dq.append([])  # row 3 blank (banner used rows 1-2)
    dq.append(["Issue", "No. of records", "What I did"])
    style_header_row(dq, 4, 3)
    actions = {
        "Duplicate ticket rows — removed":
            "Removed exact duplicates so tickets are not double-counted.",
        "Inconsistent label (case/spaces) — standardised":
            "Trimmed spaces and matched capitalisation to one standard label per value.",
        "Missing team — marked Unassigned":
            "Kept the ticket, labelled team as Unassigned, flagged for follow-up.",
        "Missing priority — excluded from SLA":
            "Priority not guessed; SLA target left blank so SLA % stays honest.",
        "Closed ticket missing close date — excluded from SLA":
            "Resolution time cannot be calculated; flagged and excluded from SLA %.",
        "Close date before open date — excluded from SLA":
            "Impossible date; flagged for correction at source, excluded from SLA %.",
    }
    for issue, count in issues.most_common():
        dq.append([issue, count, actions.get(issue, "")])
    total_row = dq.max_row + 1
    dq.cell(row=total_row, column=1, value="Total").font = \
        Font(name="Calibri", size=10, bold=True)
    dq.cell(row=total_row, column=2,
            value=f"=SUM(B5:B{total_row - 1})").font = Font(bold=True)
    for row in dq.iter_rows(min_row=5, max_row=total_row):
        for c in row:
            if row[0].row < total_row:
                c.font = BODY_FONT
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = BORDER
        dq.row_dimensions[row[0].row].height = 30
    dq.merge_cells(start_row=total_row + 2, start_column=1,
                   end_row=total_row + 2, end_column=3)
    c = dq.cell(row=total_row + 2, column=1,
                value="I did not guess any missing value. If SLA could not be checked properly, "
                      "I left it blank and wrote the issue in the last column.")
    c.font = Font(name="Calibri", size=10, italic=True, color="262626")
    c.alignment = Alignment(wrap_text=True)

    # -------------------------------------------------------------- Insights
    measured = [t for t in cleaned if t["sla_met"] is not None]
    sla_pct = (sum(1 for t in measured if t["sla_met"]) / len(measured) * 100) if measured else 0
    cat_counts = Counter(t["category"] for t in cleaned)
    top_cat, top_cat_n = cat_counts.most_common(1)[0]
    breach_by_cat = Counter(t["category"] for t in measured if not t["sla_met"])
    worst_cat, worst_cat_n = breach_by_cat.most_common(1)[0]
    team_measured = {}
    for t in measured:
        team_measured.setdefault(t["team"], []).append(t["sla_met"])
    team_sla = {team: sum(v) / len(v) * 100 for team, v in team_measured.items()
                if len(v) >= 10}
    worst_team = min(team_sla, key=team_sla.get)
    best_team = max(team_sla, key=team_sla.get)
    esc_n = sum(1 for t in cleaned if t["escalated"] == "Yes")
    csat_vals = [t["csat"] for t in cleaned if t["csat"]]
    csat_met = [t["csat"] for t in measured if t["sla_met"] and t["csat"]]
    csat_missed = [t["csat"] for t in measured if not t["sla_met"] and t["csat"]]
    flagged = sum(1 for t in cleaned if t["flag"])

    ins = wb.create_sheet("Findings")
    ins.column_dimensions["A"].width = 110
    banner(ins, 1, 1, "Findings",
           "My observations from the dashboard")
    lines = [
        ("What I found", True),
        (f"- Total 300 tickets after removing duplicates from 306 rows. "
         f"{flagged} records had some issue in the data.", False),
        (f"- SLA was met for {sla_pct:.1f}% of the {len(measured)} tickets "
         f"where SLA could be checked.", False),
        (f"- {top_cat} tickets are the highest in number ({top_cat_n}). "
         f"SLA breaches are also highest in {worst_cat} ({worst_cat_n} tickets).", False),
        (f"- {best_team} has the best SLA ({team_sla[best_team]:.1f}%). "
         f"{worst_team} is the lowest ({team_sla[worst_team]:.1f}%).", False),
        (f"- {esc_n} tickets were escalated ({esc_n / len(cleaned) * 100:.1f}%). "
         f"Mostly Critical and High priority tickets.", False),
        (f"- Average CSAT rating is {sum(csat_vals) / len(csat_vals):.2f} out of 5. "
         f"When SLA is met, rating is {sum(csat_met) / len(csat_met):.2f}. "
         f"When SLA is missed, rating drops to {sum(csat_missed) / len(csat_missed):.2f}.", False),
        ("", False),
        ("Suggestions", True),
        (f"1. {worst_cat} tickets need faster handling, because most breaches are from there.", False),
        ("2. Priority and Team should be compulsory fields while creating a ticket.", False),
        ("3. System should not allow close date before open date.", False),
        ("4. Escalated tickets should be checked every week before they cross SLA.", False),
    ]
    r = 4
    for text, is_head in lines:
        c = ins.cell(row=r, column=1, value=text)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if is_head:
            c.font = Font(name="Calibri", size=12, bold=True, color="262626")
            ins.row_dimensions[r].height = 22
        else:
            c.font = BODY_FONT
            ins.row_dimensions[r].height = 30 if len(text) > 110 else 18
        r += 1

    wb.active = wb["Dashboard"]
    wb.save(OUT)
    print(f"Saved {OUT}")
    print(f"Raw rows: {len(raw)} | Cleaned tickets: {len(cleaned)} | "
          f"Measured for SLA: {len(measured)} | SLA met: {sla_pct:.1f}%")
    print("Issues:", dict(issues))


if __name__ == "__main__":
    build()
