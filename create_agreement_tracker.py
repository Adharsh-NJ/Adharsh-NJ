#!/usr/bin/env python3
"""Generate Fusionframe client agreement & payment schedule tracker."""

from __future__ import annotations

import calendar
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

# ---------------------------------------------------------------------------
# Theme
# ---------------------------------------------------------------------------
NAVY = "1B365D"
NAVY_DARK = "12243F"
GOLD = "C4A35A"
GOLD_LIGHT = "F4E9D0"
WHITE = "FFFFFF"
OFF_WHITE = "F7F5F1"
SLATE = "334155"
MUTED = "64748B"
ROW_ALT = "EEF3F8"
GREEN = "166534"
GREEN_BG = "DCFCE7"
AMBER = "92400E"
AMBER_BG = "FEF3C7"
RED = "991B1B"
RED_BG = "FEE2E2"
BLUE = "1E40AF"
BLUE_BG = "DBEAFE"
PURPLE = "6B21A8"
PURPLE_BG = "F3E8FF"
TEAL = "0F766E"
TEAL_BG = "CCFBF1"
LINE = "CBD5E1"
TODAY = date(2026, 8, 18)

DATE_FMT = "DD-MMM-YYYY"
OUTPUT = Path("/workspace/Fusionframe_Agreement_Payment_Tracker.xlsx")


def add_months(d: date, months: int) -> date:
    month_index = d.month - 1 + months
    year = d.year + month_index // 12
    month = month_index % 12 + 1
    day = min(d.day, calendar.monthrange(year, month)[1])
    return date(year, month, day)


def iterate_payments(start: date, end: date, months: int) -> list[date]:
    dates: list[date] = []
    current = start
    while current <= end:
        dates.append(current)
        nxt = add_months(current, months)
        if nxt <= current:
            break
        current = nxt
    return dates


def fmt_list(dates: list[date]) -> str:
    return "\n".join(d.strftime("%d-%b-%Y") for d in dates)


def status_for(start: date, end: date) -> str:
    if TODAY < start:
        return "Upcoming"
    if TODAY > end:
        return "Expired"
    return "Active"


COMPANIES = [
    {
        "name": "ZEBUUNITE CAPITAL FINANCIAL CONSULTANCY L.L.C",
        "short": "Zebuunite",
        "start": date(2025, 5, 5),
        "end": date(2026, 4, 4),
        "schedule": "Half-Yearly",
        "license": "812614",
        "services": "Accounting, Bookkeeping, VAT Filing & Audit",
        "consultant": "Fusionframe Consult FZE",
        "effective": date(2025, 5, 5),
    },
    {
        "name": "AMK Global Consulting FZ-LLC",
        "short": "AMK Global",
        "start": date(2025, 9, 3),
        "end": date(2026, 9, 2),
        "schedule": "Half-Yearly",
        "license": "47015100",
        "services": "Accounting, Bookkeeping, VAT Filing & Audit",
        "consultant": "FUSIONFRAME PROJECT MANAGEMENT CO. L.L.C",
        "effective": date(2025, 9, 3),
    },
    {
        "name": "SOL STRATEGY LAB FZ-LLC",
        "short": "SOL Strategy Lab",
        "start": date(2025, 9, 22),
        "end": date(2026, 8, 21),
        "schedule": "Half-Yearly",
        "license": "47023772",
        "services": "Accounting, Bookkeeping, VAT registration & VAT filing",
        "consultant": "FUSIONFRAME PROJECT MANAGEMENT CO. L.L.C",
        "effective": date(2025, 9, 22),
    },
    {
        "name": "JARSKING GLOBAL PACKING & PACKAGING MATERIALS TRADING CO. L.L.C",
        "short": "Jarsking Global",
        "start": date(2025, 11, 10),
        "end": date(2026, 11, 9),
        "schedule": "Half-Yearly",
        "license": "1301651",
        "services": "Accounting, Bookkeeping, VAT Filing & Audit",
        "consultant": "FUSIONFRAME PROJECT MANAGEMENT CO. L.L.C",
        "effective": date(2025, 11, 10),
    },
    {
        "name": "DOCULLY SAAS TECHNOLOGIES CO. L.L.C",
        "short": "Docully",
        "start": date(2026, 1, 1),
        "end": date(2026, 12, 31),
        "schedule": "Monthly",
        "license": "1388289",
        "services": "Accounting, Bookkeeping, VAT Filing & Audit",
        "consultant": "FUSIONFRAME PROJECT MANAGEMENT CO. L.L.C",
        "effective": date(2026, 1, 1),
    },
    {
        "name": "REACTIVE TECHNOLOGIES LLC-FZ",
        "short": "Reactive Native",
        "start": date(2026, 1, 1),
        "end": date(2026, 12, 31),
        "schedule": "Quarterly",
        "license": "2643430.01",
        "services": "Monthly Accounting Review, CT Filing & VAT Filing",
        "consultant": "FUSIONFRAME PROJECT MANAGEMENT CO. L.L.C",
        "effective": date(2026, 6, 10),
    },
    {
        "name": "PSEUDOBIT SOLUTIONS – FZCO",
        "short": "Pseudobit Solutions",
        "start": date(2026, 1, 1),
        "end": date(2026, 12, 31),
        "schedule": "Half-Yearly",
        "license": "64822",
        "services": "Quarterly Accounting Review, VAT Filing & CT Filing",
        "consultant": "FUSIONFRAME PROJECT MANAGEMENT CO. L.L.C",
        "effective": date(2026, 5, 7),
    },
    {
        "name": "VISIONNAIRE MANAGEMENT CONSULTING FZ-LLC",
        "short": "Visionnaire",
        "start": date(2026, 1, 1),
        "end": date(2026, 12, 31),
        "schedule": "Half-Yearly",
        "license": "47018091",
        "services": "Accounting, Bookkeeping, CT Filing, VAT Filing & Audit",
        "consultant": "FUSIONFRAME PROJECT MANAGEMENT CO. L.L.C",
        "effective": date(2026, 1, 1),
    },
    {
        "name": "SKILLSPARK GLOBAL EDUCATION - FZCO",
        "short": "Skillspark",
        "start": date(2026, 5, 1),
        "end": date(2027, 4, 1),
        "schedule": "Half-Yearly",
        "license": "56353",
        "services": "Accounting, Bookkeeping, CT Filing, VAT Filing & Audit",
        "consultant": "FUSIONFRAME PROJECT MANAGEMENT CO. L.L.C",
        "effective": date(2026, 6, 1),
    },
]


thin = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)


def fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def font(size=11, bold=False, color=SLATE, name="Calibri") -> Font:
    return Font(name=name, size=size, bold=bold, color=color)


def align(h="left", v="center", wrap=True) -> Alignment:
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def apply_header_banner(ws, last_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)

    c1 = ws.cell(1, 1, title)
    c1.font = Font(name="Calibri", size=20, bold=True, color=WHITE)
    c1.fill = fill(NAVY)
    c1.alignment = align("left", "center", False)

    c2 = ws.cell(2, 1, subtitle)
    c2.font = Font(name="Calibri", size=11, italic=True, color=GOLD_LIGHT)
    c2.fill = fill(NAVY)
    c2.alignment = align("left", "center", False)

    c3 = ws.cell(3, 1, f"Prepared for Fusionframe  ·  As of {TODAY.strftime('%d %B %Y')}  ·  Confidential")
    c3.font = Font(name="Calibri", size=10, color=WHITE)
    c3.fill = fill(NAVY_DARK)
    c3.alignment = align("left", "center", False)

    for row in range(1, 4):
        for col in range(1, last_col + 1):
            ws.cell(row, col).fill = fill(NAVY if row < 3 else NAVY_DARK)
            ws.cell(row, col).border = Border()

    ws.row_dimensions[1].height = 32
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 18


def style_col_headers(ws, row: int, headers: list[str], colors: list[str] | None = None) -> None:
    for i, header in enumerate(headers, 1):
        cell = ws.cell(row, i, header)
        bg = colors[i - 1] if colors else NAVY
        cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        cell.fill = fill(bg)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(
            left=Side(style="thin", color=WHITE),
            right=Side(style="thin", color=WHITE),
            top=Side(style="thin", color=WHITE),
            bottom=Side(style="medium", color=GOLD),
        )
    ws.row_dimensions[row].height = 36
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"
    ws.freeze_panes = f"A{row + 1}"


def set_print(ws, title: str, last_col: int, last_row: int) -> None:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.print_title_rows = "1:5"
    ws.page_setup.horizontalCentered = True
    ws.oddHeader.left.text = title
    ws.oddFooter.left.text = "Fusionframe Project Management  |  Confidential"
    ws.oddFooter.right.text = "Page &P of &N"
    ws.print_area = f"A1:{get_column_letter(last_col)}{last_row}"
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def enrich(company: dict) -> dict:
    c = dict(company)
    start, end, schedule = c["start"], c["end"], c["schedule"]
    half = iterate_payments(start, end, 6)
    monthly = iterate_payments(start, end, 1) if schedule == "Monthly" else []
    quarterly = iterate_payments(start, end, 3) if schedule == "Quarterly" else []

    if schedule == "Half-Yearly":
        c["h1"] = half[0] if len(half) >= 1 else None
        c["h2"] = half[1] if len(half) >= 2 else None
        c["monthly"] = None
        c["quarterly"] = None
        all_pay = half
    elif schedule == "Monthly":
        c["h1"] = None
        c["h2"] = None
        c["monthly"] = monthly
        c["quarterly"] = None
        all_pay = monthly
    else:
        c["h1"] = None
        c["h2"] = None
        c["monthly"] = None
        c["quarterly"] = quarterly
        all_pay = quarterly

    upcoming = [d for d in all_pay if d >= TODAY]
    overdue = [d for d in all_pay if d < TODAY]
    c["next"] = upcoming[0] if upcoming else None
    c["last"] = overdue[-1] if overdue else None
    c["remaining"] = len(upcoming)
    c["total_payments"] = len(all_pay)
    c["status"] = status_for(start, end)
    c["term_days"] = (end - start).days + 1
    c["all_pay"] = all_pay
    return c


def build_cover(wb: Workbook, rows: list[dict]) -> None:
    ws = wb.active
    ws.title = "Cover"

    last_col = 8
    apply_header_banner(
        ws,
        last_col,
        "  FUSIONFRAME  ·  CLIENT AGREEMENT & PAYMENT TRACKER",
        "  Service agreements  ·  Half-yearly default  ·  Monthly (Docully)  ·  Quarterly (Reactive Technologies)",
    )

    for col, width in enumerate([28, 22, 18, 18, 18, 18, 22, 22], 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # KPI tiles
    kpi_row = 5
    ws.row_dimensions[4].height = 12
    labels = ["Clients on file", "Active agreements", "Expired agreements", "Half-yearly (default)", "Monthly exception", "Quarterly exception"]
    values = [
        len(rows),
        sum(1 for r in rows if r["status"] == "Active"),
        sum(1 for r in rows if r["status"] == "Expired"),
        sum(1 for r in rows if r["schedule"] == "Half-Yearly"),
        "Docully",
        "Reactive Native",
    ]
    colors = [NAVY, TEAL, "B45309", BLUE, PURPLE, "9A3412"]

    for i, (label, value, color) in enumerate(zip(labels, values, colors)):
        col = i + 1
        cell_l = ws.cell(kpi_row, col, label.upper())
        cell_l.font = Font(name="Calibri", size=8, bold=True, color=WHITE)
        cell_l.fill = fill(color)
        cell_l.alignment = align("center", "center")
        cell_v = ws.cell(kpi_row + 1, col, value)
        cell_v.font = Font(name="Calibri", size=14, bold=True, color=color)
        cell_v.fill = fill(OFF_WHITE)
        cell_v.alignment = align("center", "center")
        cell_v.border = thin
        cell_l.border = thin
        ws.column_dimensions[get_column_letter(col)].width = 22
    ws.row_dimensions[kpi_row].height = 18
    ws.row_dimensions[kpi_row + 1].height = 28

    # Legend / rules
    ws.merge_cells("A8:F8")
    h = ws.cell(8, 1, "PAYMENT SCHEDULE RULES")
    h.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    h.fill = fill(NAVY)
    h.alignment = align("left", "center")
    for col in range(1, 7):
        ws.cell(8, col).fill = fill(NAVY)

    rules = [
        ("Default — Half-yearly", "All companies unless listed as an exception. 1st payment on the agreement start date; 2nd payment six months later, provided it falls on or before the agreement end date.", GOLD, NAVY),
        ("Docully — Monthly", "DOCULLY SAAS TECHNOLOGIES CO. L.L.C is billed on the same calendar day each month from start date through end date (12 payments for 01-Jan-2026 to 31-Dec-2026).", PURPLE, WHITE),
        ("Reactive Native — Quarterly", "REACTIVE TECHNOLOGIES LLC-FZ is billed every three months from the agreement start date (four payments: Jan / Apr / Jul / Oct 2026).", "9A3412", WHITE),
        ("Date logic", "Payment dates are calculated from the contractual period (start–end), not the signature / effective date, where those differ. Dates use DD-MMM-YYYY.", BLUE, WHITE),
        ("Status", f"Active = today ({TODAY.strftime('%d-%b-%Y')}) falls within the agreement period. Upcoming = not yet started. Expired = period has ended.", TEAL, WHITE),
    ]
    r = 9
    for title, body, bar, _ in rules:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        cell = ws.cell(r, 1, f"  {title}")
        cell.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
        cell.fill = fill(bar if bar != GOLD else NAVY)
        # gold bar for first is navy with gold text
        if title.startswith("Default"):
            cell.fill = fill(NAVY)
            cell.font = Font(name="Calibri", size=11, bold=True, color=GOLD)
        ws.row_dimensions[r].height = 20
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        b = ws.cell(r, 1, f"  {body}")
        b.font = font(10, color=SLATE)
        b.fill = fill(OFF_WHITE)
        b.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 36
        r += 1

    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=6)
    n = ws.cell(r + 1, 1, "  Workbook tabs:  Cover  ·  Agreement Tracker  ·  Payment Calendar  ·  Next 90 Days  ·  Notes")
    n.font = Font(name="Calibri", size=10, italic=True, color=MUTED)
    n.alignment = align("left", "center")

    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    set_print(ws, "Cover", 6, r + 1)
    ws.row_dimensions[kpi_row + 1].height = 32


def build_tracker(wb: Workbook, rows: list[dict]) -> None:
    ws = wb.create_sheet("Agreement Tracker")
    last_col = 12

    apply_header_banner(
        ws,
        last_col,
        "  AGREEMENT PERIOD & PAYMENT SCHEDULE TRACKER",
        "  Half-yearly dates apply to all default clients  ·  Monthly column is Docully only  ·  Quarterly column is Reactive Native only",
    )

    headers = [
        "Sl. No.",
        "Company Name",
        "Agreement Start Date",
        "Agreement End Date",
        "1st Half-Yearly Payment Date",
        "2nd Half-Yearly Payment Date",
        "Monthly Payment Date – Docully",
        "Quarterly Payment Date – Reactive Native",
        "Payment Frequency",
        "Agreement Status",
        "Next Payment Date",
        "Payments Remaining",
    ]
    header_colors = [
        NAVY, NAVY, NAVY, NAVY,
        TEAL, TEAL,
        PURPLE,
        "9A3412",
        NAVY, NAVY, NAVY, NAVY,
    ]
    style_col_headers(ws, 5, headers, header_colors)

    widths = [10, 52, 18, 18, 18, 18, 22, 22, 16, 14, 18, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for idx, c in enumerate(rows, 1):
        excel_row = 5 + idx
        alt = fill(ROW_ALT) if idx % 2 == 0 else fill(WHITE)
        if c["schedule"] == "Monthly":
            alt = fill(PURPLE_BG)
        elif c["schedule"] == "Quarterly":
            alt = fill("FFEDD5")

        values = [
            idx,
            c["name"],
            c["start"],
            c["end"],
            c["h1"] if c["h1"] else "—",
            c["h2"] if c["h2"] else "—",
            fmt_list(c["monthly"]) if c["monthly"] else "—",
            fmt_list(c["quarterly"]) if c["quarterly"] else "—",
            c["schedule"],
            c["status"],
            c["next"] if c["next"] else "—",
            c["remaining"],
        ]
        for col, val in enumerate(values, 1):
            cell = ws.cell(excel_row, col, val)
            cell.fill = alt
            cell.border = thin
            cell.font = font(10, bold=(col == 2), color=SLATE)
            cell.alignment = align("center" if col != 2 else "left", "center")
            if isinstance(val, date):
                cell.number_format = DATE_FMT
                cell.alignment = align("center", "center")

        # taller row for Docully monthly list
        ws.row_dimensions[excel_row].height = 168 if c["schedule"] == "Monthly" else (72 if c["schedule"] == "Quarterly" else 28)

        # status colour
        st = ws.cell(excel_row, 10)
        if c["status"] == "Active":
            st.fill = fill(GREEN_BG)
            st.font = font(10, bold=True, color=GREEN)
        elif c["status"] == "Expired":
            st.fill = fill(RED_BG)
            st.font = font(10, bold=True, color=RED)
        else:
            st.fill = fill(BLUE_BG)
            st.font = font(10, bold=True, color=BLUE)

        freq = ws.cell(excel_row, 9)
        freq.font = font(10, bold=True, color=WHITE)
        if c["schedule"] == "Half-Yearly":
            freq.fill = fill(TEAL)
        elif c["schedule"] == "Monthly":
            freq.fill = fill(PURPLE)
        else:
            freq.fill = fill("9A3412")

    last_data = 5 + len(rows)

    # legend row
    note_row = last_data + 2
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=12)
    note = ws.cell(
        note_row,
        1,
        "  Notes:  “—” means the column does not apply to that client.  Half-yearly payment 1 = agreement start date; payment 2 = start date + 6 months.  "
        "Monthly (Docully) and quarterly (Reactive Native) dates are listed in full within their dedicated columns.  "
        "Additional frequency / status columns are provided for filtering and operational tracking.",
    )
    note.font = Font(name="Calibri", size=9, italic=True, color=MUTED)
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[note_row].height = 36

    ws.auto_filter.ref = f"A5:L{last_data}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = TEAL
    ws.auto_filter.ref = f"A5:L{last_data}"
    set_print(ws, "Agreement Tracker", 12, note_row)
    ws.page_setup.fitToHeight = 0
    ws.sheet_view.zoomScale = 110

    # highlight next payment if within 30 days via conditional formatting
    ws.conditional_formatting.add(
        f"K6:K{last_data}",
        FormulaRule(
            formula=[f"AND(ISNUMBER(K6),K6>=TODAY(),K6<=TODAY()+30)"],
            fill=fill(AMBER_BG),
            font=Font(name="Calibri", size=10, bold=True, color=AMBER),
        ),
    )


def build_calendar(wb: Workbook, rows: list[dict]) -> None:
    ws = wb.create_sheet("Payment Calendar")
    apply_header_banner(
        ws,
        9,
        "  PAYMENT CALENDAR  ·  ONE ROW PER INSTALMENT",
        "  Use this sheet to sort, filter, and mark collections  ·  Status is relative to 18 August 2026",
    )
    headers = [
        "Sl. No.",
        "Company Name",
        "Short Name",
        "Payment Frequency",
        "Instalment No.",
        "Payment Date",
        "Agreement End Date",
        "Collection Status",
        "Days from As-of Date",
    ]
    style_col_headers(ws, 5, headers)
    widths = [10, 52, 20, 16, 14, 16, 18, 18, 20]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    line = 6
    n = 1
    for c in rows:
        for i, pdt in enumerate(c["all_pay"], 1):
            if pdt < TODAY:
                coll = "Due / Past"
            elif pdt == TODAY:
                coll = "Due Today"
            else:
                coll = "Upcoming"
            vals = [n, c["name"], c["short"], c["schedule"], i, pdt, c["end"], coll, (pdt - TODAY).days]
            alt = fill(WHITE) if n % 2 else fill(ROW_ALT)
            if coll == "Upcoming" and 0 <= (pdt - TODAY).days <= 30:
                alt = fill(AMBER_BG)
            if coll == "Due Today":
                alt = fill(GREEN_BG)
            for col, val in enumerate(vals, 1):
                cell = ws.cell(line, col, val)
                cell.fill = alt
                cell.border = thin
                cell.font = font(10, color=SLATE)
                cell.alignment = align("center" if col != 2 else "left", "center", False)
                if isinstance(val, date):
                    cell.number_format = DATE_FMT
            st = ws.cell(line, 8)
            st.font = font(10, bold=True, color=WHITE)
            if coll == "Upcoming":
                st.fill = fill(BLUE)
            elif coll == "Due Today":
                st.fill = fill(TEAL)
            else:
                st.fill = fill(MUTED)
            freq = ws.cell(line, 4)
            freq.font = font(9, bold=True, color=WHITE)
            freq.fill = fill(TEAL if c["schedule"] == "Half-Yearly" else PURPLE if c["schedule"] == "Monthly" else "9A3412")
            line += 1
            n += 1

    last = line - 1
    ws.auto_filter.ref = f"A5:I{last}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = GOLD
    set_print(ws, "Payment Calendar", 9, last)
    ws.page_setup.fitToHeight = 0


def build_next90(wb: Workbook, rows: list[dict]) -> None:
    ws = wb.create_sheet("Next 90 Days")
    apply_header_banner(
        ws,
        7,
        "  COLLECTIONS FOCUS  ·  NEXT 90 DAYS",
        f"  Payments falling between {TODAY.strftime('%d-%b-%Y')} and {(TODAY + timedelta(days=90)).strftime('%d-%b-%Y')}",
    )
    headers = [
        "Priority",
        "Company Name",
        "Payment Frequency",
        "Payment Date",
        "Days Until Due",
        "Agreement Status",
        "Action",
    ]
    style_col_headers(ws, 5, headers, [NAVY] * 7)
    widths = [12, 52, 18, 18, 16, 16, 36]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    horizon = TODAY + timedelta(days=90)
    upcoming = []
    for c in rows:
        for pdt in c["all_pay"]:
            if TODAY <= pdt <= horizon:
                upcoming.append((pdt, c))
    upcoming.sort(key=lambda x: x[0])

    if not upcoming:
        ws.merge_cells("A6:G6")
        ws.cell(6, 1, "No payments fall due in the next 90 days as of the as-of date.").font = font(11, italic=True, color=MUTED)

    for i, (pdt, c) in enumerate(upcoming, 1):
        days = (pdt - TODAY).days
        if days <= 14:
            action = "Raise invoice this week"
            pfill, pfont = AMBER_BG, AMBER
            pr = "High"
        elif days <= 45:
            action = "Schedule invoice in the next cycle"
            pfill, pfont = BLUE_BG, BLUE
            pr = "Medium"
        else:
            action = "Monitor — later in the 90-day window"
            pfill, pfont = GREEN_BG, GREEN
            pr = "Planned"
        vals = [pr, c["name"], c["schedule"], pdt, days, c["status"], action]
        excel_row = 5 + i
        for col, val in enumerate(vals, 1):
            cell = ws.cell(excel_row, col, val)
            cell.fill = fill(pfill)
            cell.border = thin
            cell.font = font(10, color=SLATE)
            cell.alignment = align("center" if col != 2 else "left", "center", False)
            if isinstance(val, date):
                cell.number_format = DATE_FMT
        ws.cell(excel_row, 1).font = font(10, bold=True, color=pfont)
        ws.row_dimensions[excel_row].height = 22

    last = 5 + max(len(upcoming), 1)
    ws.auto_filter.ref = f"A5:G{last}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "B45309"
    set_print(ws, "Next 90 Days", 7, last)


def build_notes(wb: Workbook, rows: list[dict]) -> None:
    ws = wb.create_sheet("Notes & Source Data")
    apply_header_banner(
        ws,
        8,
        "  SOURCE AGREEMENTS  ·  CALCULATION NOTES",
        "  Client legal names, licence numbers, service scope, and how each payment date was derived",
    )
    headers = [
        "Sl. No.",
        "Legal Name",
        "Trading / Short Name",
        "Licence No.",
        "Services",
        "Effective / Signed Date",
        "Contract Period",
        "How payment dates were calculated",
    ]
    style_col_headers(ws, 5, headers)
    widths = [10, 48, 20, 14, 40, 18, 28, 55]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for idx, c in enumerate(rows, 1):
        excel_row = 5 + idx
        how = {
            "Half-Yearly": (
                f"1st half-yearly payment on start date {c['start'].strftime('%d-%b-%Y')}; "
                f"2nd on {c['h2'].strftime('%d-%b-%Y') if c['h2'] else 'n/a'} (start + 6 months)."
            ),
            "Monthly": (
                "Exception: monthly on the 1st of each month from Jan-2026 through Dec-2026 "
                "(same day-of-month as the 01-Jan-2026 start date). Half-yearly columns are not used."
            ),
            "Quarterly": (
                "Exception: quarterly from 01-Jan-2026 every 3 months "
                "(01-Jan, 01-Apr, 01-Jul, 01-Oct-2026). Half-yearly columns are not used."
            ),
        }[c["schedule"]]
        vals = [
            idx,
            c["name"],
            c["short"],
            c["license"],
            c["services"],
            c["effective"],
            f"{c['start'].strftime('%d-%b-%Y')}  →  {c['end'].strftime('%d-%b-%Y')}",
            how,
        ]
        alt = fill(ROW_ALT) if idx % 2 == 0 else fill(WHITE)
        for col, val in enumerate(vals, 1):
            cell = ws.cell(excel_row, col, val)
            cell.fill = alt
            cell.border = thin
            cell.font = font(10, color=SLATE)
            cell.alignment = Alignment(horizontal="left" if col in (2, 5, 8) else "center", vertical="center", wrap_text=True)
            if isinstance(val, date):
                cell.number_format = DATE_FMT
        ws.row_dimensions[excel_row].height = 48

    last = 5 + len(rows)
    foot = last + 2
    ws.merge_cells(start_row=foot, start_column=1, end_row=foot + 3, end_column=8)
    text = (
        "Methodology: Payment dates follow the contractual coverage period stated in each Service Agreement "
        "(“for the period of …”), not the later signature/effective date where the two differ "
        "(e.g. Skillspark period 01-May-2026 to 01-Apr-2027, effective 01-Jun-2026; "
        "Reactive Technologies period 01-Jan-2026 to 31-Dec-2026, effective 10-Jun-2026; "
        "Pseudobit period 01-Jan-2026 to 31-Dec-2026, effective 07-May-2026). "
        "If a computed instalment would fall after the agreement end date, it is omitted. "
        "Day-of-month is preserved; if that day does not exist in the target month, the last day of the month is used. "
        "As-of date for Status / Next Payment / Next 90 Days is 18 August 2026."
    )
    cell = ws.cell(foot, 1, text)
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    cell.font = font(10, color=SLATE)
    cell.fill = fill(OFF_WHITE)
    ws.row_dimensions[foot].height = 80

    ws.auto_filter.ref = f"A5:H{last}"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = MUTED
    set_print(ws, "Notes & Source Data", 8, foot + 3)


def main() -> None:
    rows = [enrich(c) for c in COMPANIES]
    wb = Workbook()
    wb.properties.title = "Fusionframe Client Agreement & Payment Tracker"
    wb.properties.creator = "Fusionframe Project Management"
    wb.properties.description = (
        "Tracks client service-agreement periods and payment schedules: "
        "half-yearly (default), monthly (Docully), quarterly (Reactive Technologies / Reactive Native)."
    )

    build_cover(wb, rows)
    build_tracker(wb, rows)
    build_calendar(wb, rows)
    build_next90(wb, rows)
    build_notes(wb, rows)

    # named today for formulas
    wb.defined_names.add(DefinedName(name="AsOfDate", attr_text=f"DATE({TODAY.year},{TODAY.month},{TODAY.day})"))

    wb.save(OUTPUT)
    print(f"Wrote {OUTPUT}")


if __name__ == "__main__":
    main()
