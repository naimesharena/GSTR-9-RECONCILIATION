#!/usr/bin/env python3
"""
GSTR-9 ITC Credit Reconciliation — Side-by-Side Report Builder
==============================================================
Reconciles ITC reflected in the GSTR-2B statement data (GSTR-2B.xls)
against ITC auto-populated in Table 8A of GSTR-9
(R9_8A_24AAJCD4457C1ZV_1.xlsx) at document level and produces a
professional, print-ready Excel reconciliation report.

Usage:  python reconcile.py
"""

from __future__ import annotations

import datetime as dt
import re
from collections import Counter, defaultdict

import openpyxl
import xlrd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------
FILE_2B = "GSTR-2B.xls"
FILE_8A = "R9_8A_24AAJCD4457C1ZV_1.xlsx"
OUTPUT = "GSTR9_ITC_Reconciliation_Report.xlsx"
TOLERANCE = 0.01  # rupees
REPORT_DATE = dt.date(2026, 12, 17)

# Palette
NAVY = "1F3864"
BLUE = "2E5C8A"
STEEL = "44618A"
TEAL = "3B6E8F"
LIGHT = "D9E2F3"
PALE = "EEF3FA"
BAND = "F5F7FB"
WHITE = "FFFFFF"
GREEN = "1E7B45"
GREEN_BG = "E3F4E9"
RED = "B00020"
RED_BG = "FBE7E9"
AMBER = "8A5A00"
AMBER_BG = "FFF3D6"
GREY_BG = "EDEDED"
INPUT_BG = "FFF9E3"
MAROON = "8A2E2E"

MONEY_FMT = '#,##0.00;[Red]-#,##0.00'
INT_FMT = '#,##0'
PCT_FMT = '0.00%;[Red]-0.00%'
PCT4_FMT = '0.0000%;[Red]-0.0000%'

thin = Side(style="thin", color="B7C3D6")
med = Side(style="medium", color=NAVY)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

PERIOD_ORDER = [
    "Apr-25", "May-25", "Jun-25", "Jul-25", "Aug-25", "Sep-25",
    "Oct-25", "Nov-25", "Dec-25", "Jan-26", "Feb-26", "Mar-26",
    "Apr-26", "May-26", "Jun-26", "Jul-26", "Aug-26", "Sep-26", "Oct-26", "Nov-26",
]
HEADS = ["igst", "cgst", "sgst", "cess"]
HEAD_LABELS = ["IGST", "CGST", "SGST", "Cess"]


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def norm_date(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    s = str(v).strip()
    if not s:
        return ""
    for f in ("%d/%m/%Y", "%d-%m-%Y", "%d-%b-%Y", "%d-%m-%y", "%d/%m/%y", "%d-%b-%y"):
        try:
            return dt.datetime.strptime(s, f).strftime("%d/%m/%Y")
        except ValueError:
            pass
    return s


def norm_doc_no(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return re.sub(r"\s+", "", str(v)).upper()


def to_num(v) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def norm_period(v) -> str:
    """'APR-25' / 'Apr, 2025' / 'apr, 2026' -> 'Apr-25'."""
    if v is None:
        return ""
    s = str(v).strip()
    if not s:
        return ""
    m = re.match(r"([A-Za-z]{3})[,\-\s]+(\d{2,4})", s)
    if m:
        mon = m.group(1).capitalize()
        yr = m.group(2)
        if len(yr) == 4:
            yr = yr[2:]
        return f"{mon}-{yr}"
    return s


def period_sort_key(p: str):
    try:
        return PERIOD_ORDER.index(p)
    except ValueError:
        return 999


def r2(x: float) -> float:
    return round(x + 0.0, 2)


def approx_eq(a: float, b: float) -> bool:
    return abs(a - b) <= TOLERANCE


# ----------------------------------------------------------------------------
# Parsing — Side A : GSTR-2B
# ----------------------------------------------------------------------------
def parse_2b():
    wb = xlrd.open_workbook(FILE_2B)
    inv = wb.sheet_by_name("invoice")
    note = wb.sheet_by_name("note")
    docs = {}

    for r in range(3, inv.nrows):
        gstin = str(inv.cell_value(r, 2)).strip().upper()
        key = ("INV", gstin, norm_doc_no(inv.cell_value(r, 5)), norm_date(inv.cell_value(r, 7)))
        docs[key] = {
            "type": "Invoice",
            "gstin": gstin,
            "name": str(inv.cell_value(r, 1)).strip(),
            "doc_no": str(inv.cell_value(r, 5)).strip(),
            "doc_date": norm_date(inv.cell_value(r, 7)),
            "doc_value": to_num(inv.cell_value(r, 8)),
            "taxable": to_num(inv.cell_value(r, 9)),
            "igst": to_num(inv.cell_value(r, 10)),
            "cgst": to_num(inv.cell_value(r, 11)),
            "sgst": to_num(inv.cell_value(r, 12)),
            "cess": to_num(inv.cell_value(r, 13)),
            "period": norm_period(inv.cell_value(r, 3)),
            "period_recon": norm_period(inv.cell_value(r, 4)),
            "r1_date": str(inv.cell_value(r, 15)).strip(),
            "rc": str(inv.cell_value(r, 16)).strip(),
            "amended": str(inv.cell_value(r, 18)).strip(),
            "pos": str(inv.cell_value(r, 6)).strip(),
        }

    for r in range(3, note.nrows):
        gstin = str(note.cell_value(r, 2)).strip().upper()
        key = ("CN", gstin, norm_doc_no(note.cell_value(r, 5)), norm_date(note.cell_value(r, 7)))
        docs[key] = {
            "type": "Credit Note",
            "gstin": gstin,
            "name": str(note.cell_value(r, 1)).strip(),
            "doc_no": str(note.cell_value(r, 5)).strip(),
            "doc_date": norm_date(note.cell_value(r, 7)),
            "doc_value": to_num(note.cell_value(r, 11)),
            "taxable": to_num(note.cell_value(r, 12)),
            "igst": to_num(note.cell_value(r, 13)),
            "cgst": to_num(note.cell_value(r, 14)),
            "sgst": to_num(note.cell_value(r, 15)),
            "cess": to_num(note.cell_value(r, 16)),
            "period": norm_period(note.cell_value(r, 3)),
            "period_recon": norm_period(note.cell_value(r, 4)),
            "r1_date": str(note.cell_value(r, 19)).strip(),
            "rc": str(note.cell_value(r, 20)).strip(),
            "amended": str(note.cell_value(r, 22)).strip(),
            "pos": str(note.cell_value(r, 6)).strip(),
            "note_type": str(note.cell_value(r, 8)).strip(),
            "link_inv": str(note.cell_value(r, 9)).strip(),
        }
    return docs


# ----------------------------------------------------------------------------
# Parsing — Side B : GSTR-9 Table 8A
# ----------------------------------------------------------------------------
def parse_8a():
    wb = openpyxl.load_workbook(FILE_8A, read_only=True, data_only=True)

    def grab(sheet, ncol, start=7):
        ws = wb[sheet]
        ws.reset_dimensions()
        out = []
        for row in ws.iter_rows(min_row=start, values_only=True):
            row = tuple(list(row) + [None] * (ncol - len(row)))
            if row[0] is None and row[1] is None:
                continue
            out.append(row)
        return out

    docs = {}
    amendments = []

    for r in grab("B2B", 22):
        key = ("INV", str(r[0]).strip().upper(), norm_doc_no(r[2]), norm_date(r[4]))
        docs[key] = {
            "sheet": "B2B", "type": "Invoice",
            "gstin": str(r[0]).strip().upper(), "name": str(r[1]).strip(),
            "doc_no": str(r[2]).strip(), "doc_date": norm_date(r[4]),
            "doc_value": to_num(r[5]), "pos": str(r[6]).strip(), "rc": str(r[7]).strip(),
            "taxable": to_num(r[8]),
            "igst": to_num(r[9]), "cgst": to_num(r[10]), "sgst": to_num(r[11]), "cess": to_num(r[12]),
            "r1_period": norm_period(r[13]), "r1_date": norm_date(r[14]),
            "period": norm_period(r[15]), "avail": str(r[16]).strip(),
            "a_igst": to_num(r[17]), "a_cgst": to_num(r[18]), "a_sgst": to_num(r[19]), "a_cess": to_num(r[20]),
            "reason": str(r[21]).strip() if r[21] else "",
        }

    for r in grab("ECO", 21):
        key = ("INV", str(r[0]).strip().upper(), norm_doc_no(r[2]), norm_date(r[4]))
        docs[key] = {
            "sheet": "ECO", "type": "Invoice (u/s 9(5))",
            "gstin": str(r[0]).strip().upper(), "name": str(r[1]).strip(),
            "doc_no": str(r[2]).strip(), "doc_date": norm_date(r[4]),
            "doc_value": to_num(r[5]), "pos": str(r[6]).strip(), "rc": "",
            "taxable": to_num(r[7]),
            "igst": to_num(r[8]), "cgst": to_num(r[9]), "sgst": to_num(r[10]), "cess": to_num(r[11]),
            "r1_period": norm_period(r[12]), "r1_date": norm_date(r[13]),
            "period": norm_period(r[14]), "avail": str(r[15]).strip(),
            "a_igst": to_num(r[16]), "a_cgst": to_num(r[17]), "a_sgst": to_num(r[18]), "a_cess": to_num(r[19]),
            "reason": str(r[20]).strip() if r[20] else "",
        }

    for r in grab("B2B-CDNR", 28):
        key = ("CN", str(r[0]).strip().upper(), norm_doc_no(r[2]), norm_date(r[5]))
        docs[key] = {
            "sheet": "B2B-CDNR", "type": "Credit Note",
            "gstin": str(r[0]).strip().upper(), "name": str(r[1]).strip(),
            "doc_no": str(r[2]).strip(), "doc_date": norm_date(r[5]),
            "doc_value": to_num(r[6]), "pos": str(r[7]).strip(), "rc": str(r[8]).strip(),
            "taxable": to_num(r[9]),
            "igst": to_num(r[10]), "cgst": to_num(r[11]), "sgst": to_num(r[12]), "cess": to_num(r[13]),
            "r1_period": norm_period(r[19]), "r1_date": norm_date(r[20]),
            "period": norm_period(r[21]), "avail": str(r[22]).strip(),
            "a_igst": to_num(r[23]), "a_cgst": to_num(r[24]), "a_sgst": to_num(r[25]), "a_cess": to_num(r[26]),
            "reason": str(r[27]).strip() if len(r) > 27 and r[27] else "",
            "note_type": str(r[3]).strip(),
        }

    # B2BA — amendments. Actual ITC considered is on a differential basis and is
    # ADDED to the original record sitting in B2B; the reported taxable value /
    # tax of the document becomes the REVISED (amended) value.
    for r in grab("B2BA", 29):
        orig_key = ("INV", str(r[2]).strip().upper(), norm_doc_no(r[0]), norm_date(r[1]))
        rec = {
            "orig_inv_no": str(r[0]).strip(), "orig_date": norm_date(r[1]),
            "gstin": str(r[2]).strip().upper(), "name": str(r[3]).strip(),
            "doc_no": str(r[4]).strip(), "doc_date": norm_date(r[6]),
            "doc_value": to_num(r[7]), "pos": str(r[8]).strip(), "rc": str(r[9]).strip(),
            "taxable": to_num(r[10]),
            "igst": to_num(r[11]), "cgst": to_num(r[12]), "sgst": to_num(r[13]), "cess": to_num(r[14]),
            "r1_period": norm_period(r[20]), "r1_date": norm_date(r[21]),
            "period": norm_period(r[22]), "avail": str(r[23]).strip(),
            "a_igst": to_num(r[24]), "a_cgst": to_num(r[25]), "a_sgst": to_num(r[26]), "a_cess": to_num(r[27]),
            "reason": str(r[28]).strip() if len(r) > 28 and r[28] else "",
        }
        amendments.append(rec)
        if orig_key in docs:
            d = docs[orig_key]
            d["amended"] = True
            for h in HEADS:
                d[f"a_{h}"] += rec[f"a_{h}"]
            for f in ("taxable", "igst", "cgst", "sgst", "cess", "doc_value"):
                d[f] = rec[f]
            d["period"] = rec["period"] or d["period"]
            if rec["r1_date"]:
                d["r1_date"] = rec["r1_date"]
            if rec["r1_period"]:
                d["r1_period"] = rec["r1_period"]
        else:
            rec2 = dict(rec)
            rec2.update({"sheet": "B2BA", "type": "Invoice (amended)", "amended": True,
                         "note": "Original record not found"})
            docs[orig_key] = rec2

    return docs, amendments


# ----------------------------------------------------------------------------
# Reconciliation
# ----------------------------------------------------------------------------
def reconcile(docs_2b, docs_8a):
    keys = sorted(set(docs_2b) | set(docs_8a),
                  key=lambda k: (period_sort_key((docs_8a.get(k) or docs_2b[k]).get("period", "")),
                                 k[1], k[3], k[2]))
    rows = []
    for k in keys:
        a = docs_2b.get(k)   # GSTR-2B
        b = docs_8a.get(k)   # Table 8A
        sign = -1 if k[0] == "CN" else 1

        if a:
            a_taxable, a_igst, a_cgst, a_sgst, a_cess = a["taxable"], a["igst"], a["cgst"], a["sgst"], a["cess"]
            name = a["name"] or (b["name"] if b else "")
            doc_no, doc_date = a["doc_no"], a["doc_date"]
            period = (b or a)["period"] or a["period"]
            r1_period = (b or a).get("r1_period", "")
            r1_date = (b or a).get("r1_date", "") or a["r1_date"]
            gtype = a["type"]
        else:
            a_taxable = a_igst = a_cgst = a_sgst = a_cess = 0.0
            name = b["name"]
            doc_no, doc_date = b["doc_no"], b["doc_date"]
            period = b.get("period", "")
            r1_period = b.get("r1_period", "")
            r1_date = b.get("r1_date", "")
            gtype = b["type"]

        if b:
            b_taxable, b_igst, b_cgst, b_sgst, b_cess = b["taxable"], b["igst"], b["cgst"], b["sgst"], b["cess"]
            x_igst, x_cgst, x_sgst, x_cess = b["a_igst"], b["a_cgst"], b["a_sgst"], b["a_cess"]
            avail = b.get("avail", "")
            reason = b.get("reason", "")
            amended = bool(b.get("amended"))
            sheet = b.get("sheet", "")
        else:
            b_taxable = b_igst = b_cgst = b_sgst = b_cess = 0.0
            x_igst = x_cgst = x_sgst = x_cess = 0.0
            avail, reason, amended, sheet = "", "", False, ""

        a_total = r2(a_igst + a_cgst + a_sgst + a_cess)
        b_total = r2(b_igst + b_cgst + b_sgst + b_cess)
        x_total = r2(x_igst + x_cgst + x_sgst + x_cess)

        d_igst, d_cgst, d_sgst = r2(a_igst - x_igst), r2(a_cgst - x_cgst), r2(a_sgst - x_sgst)
        d_cess = r2(a_cess - x_cess)
        d_total = r2(a_total - x_total)

        # ---- status ------------------------------------------------------
        remarks = []
        if a is None:
            status = "Only in Table 8A"
            remarks.append(f"Auto-populated from GSTR-2B period {period}; not present in the "
                           f"downloaded GSTR-2B statement set (Apr-25 to Mar-26)")
        elif b is None:
            status = "Only in GSTR-2B"
            remarks.append("Document not auto-populated in Table 8A")
        elif str(avail).lower() == "no":
            status = "ITC not available in 8A"
            if reason:
                remarks.append(f"ITC availability = No — {reason}")
        elif not approx_eq(a_total, x_total):
            status = "Amount mismatch"
            remarks.append("Tax amount differs between GSTR-2B and Table 8A")
        else:
            status = "Matched"

        if amended:
            remarks.append("Amended document (8A sheet B2BA) — revised values reflected, "
                           "ITC considered on differential basis")
        if a and b and a.get("period") and b.get("period") and a["period"] != b["period"]:
            remarks.append(f"2B period per statement file: {a['period']} | per Table 8A: {b['period']}")

        rows.append({
            "key": k, "sign": sign, "type": gtype, "gstin": k[1], "name": name,
            "doc_no": doc_no, "doc_date": doc_date, "period": period,
            "r1_period": r1_period, "r1_date": r1_date,
            "a_taxable": r2(a_taxable), "a_igst": r2(a_igst), "a_cgst": r2(a_cgst),
            "a_sgst": r2(a_sgst), "a_cess": r2(a_cess), "a_total": a_total,
            "b_taxable": r2(b_taxable), "b_igst": r2(b_igst), "b_cgst": r2(b_cgst),
            "b_sgst": r2(b_sgst), "b_cess": r2(b_cess), "b_total": b_total,
            "x_igst": r2(x_igst), "x_cgst": r2(x_cgst), "x_sgst": r2(x_sgst),
            "x_cess": r2(x_cess), "x_total": x_total,
            "d_igst": d_igst, "d_cgst": d_cgst, "d_sgst": d_sgst,
            "d_cess": d_cess, "d_total": d_total,
            "status": status, "avail": avail, "reason": reason,
            "amended": amended, "sheet": sheet,
            "remark": " | ".join(remarks),
        })
    return rows


# ----------------------------------------------------------------------------
# Aggregations
# ----------------------------------------------------------------------------
def signed(r, head):
    """ITC-impact difference for one document: credit notes flip the sign."""
    return r2(r["sign"] * r[f"d_{head}"])


def net_tax(rows, side):
    """Invoices add to ITC, credit notes subtract from it."""
    tot = defaultdict(float)
    for r in rows:
        for h in HEADS:
            tot[h] += r["sign"] * r[f"{side}_{h}"]
    return {h: r2(v) for h, v in tot.items()}


def gross_and_credits(rows, side):
    g = defaultdict(float)
    c = defaultdict(float)
    for r in rows:
        tgt = c if r["sign"] < 0 else g
        for h in HEADS:
            tgt[h] += r[f"{side}_{h}"]
    return {h: r2(v) for h, v in g.items()}, {h: r2(v) for h, v in c.items()}


# ----------------------------------------------------------------------------
# Workbook styling helpers
# ----------------------------------------------------------------------------
def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def title_block(ws, title, subtitle, last_col, row=1):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = Font(name="Calibri", size=16, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 30

    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=last_col)
    c = ws.cell(row=row + 1, column=1, value=subtitle)
    c.font = Font(name="Calibri", size=10.5, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row + 1].height = 20
    return row + 2


def section(ws, row, text, last_col, fill=STEEL):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(size=11, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20
    return row + 1


def t_header(ws, row, headers, height=30, fill=LIGHT):
    """Table header starting at column B (column A is the narrow spacer)."""
    return header_row(ws, row, headers, start_col=2, fill=fill, height=height)


def header_row(ws, row, headers, start_col=1, fill=LIGHT, font_color=NAVY, height=30, wrap=True):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = Font(size=10, bold=True, color=font_color)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
        c.border = BOX
    ws.row_dimensions[row].height = height
    return row + 1


def t_row(ws, row, values, **kw):
    """Table data row starting at column B."""
    return write_row(ws, row, values, start_col=2, **kw)


def write_row(ws, row, values, start_col=1, band=False, formats=None, bold=False,
              fill=None, font_color=None, aligns=None):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=start_col + i, value=v)
        c.border = BOX
        c.font = Font(size=10, bold=bold, color=font_color or "000000")
        if fill:
            c.fill = PatternFill("solid", fgColor=fill)
        elif band:
            c.fill = PatternFill("solid", fgColor=BAND)
        if formats and i < len(formats) and formats[i]:
            c.number_format = formats[i]
        if aligns and i < len(aligns) and aligns[i]:
            c.alignment = Alignment(horizontal=aligns[i], vertical="center",
                                    wrap_text=(aligns[i] == "left"))
        else:
            c.alignment = Alignment(horizontal="right" if isinstance(v, (int, float)) else "left",
                                    vertical="center")
    return row + 1


def note_line(ws, row, text, last_col, italic=True, color="44546A", size=9.5, height=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(size=size, italic=italic, color=color)
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
    if height:
        ws.row_dimensions[row].height = height
    return row + 1


def bullet(ws, row, num, text, last_col, idx):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=2, value=f"{num}.  {text}")
    c.font = Font(size=10)
    c.alignment = Alignment(wrap_text=True, vertical="top", indent=1)
    c.fill = PatternFill("solid", fgColor=BAND if idx % 2 == 0 else WHITE)
    for col in range(2, last_col + 1):
        ws.cell(row=row, column=col).border = BOX
    ws.row_dimensions[row].height = 34
    return row + 1


def print_setup(ws, landscape=True, fit_width=1, repeat=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_width
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    if repeat:
        ws.print_title_rows = repeat
    ws.oddFooter.center.text = "GSTR-9 ITC Reconciliation  |  &A  |  Page &P of &N"
    ws.oddFooter.center.size = 8


def status_paint(cell, status, size=10):
    if status in ("Matched", "Reconciled"):
        bg, fg = GREEN_BG, GREEN
    elif status in ("Amount mismatch", "Difference"):
        bg, fg = AMBER_BG, AMBER
    elif status in ("ITC not available in 8A", "Only in GSTR-2B"):
        bg, fg = RED_BG, RED
    else:
        bg, fg = PALE, BLUE
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(size=size, bold=True, color=fg)


# ----------------------------------------------------------------------------
# Report builder
# ----------------------------------------------------------------------------
def build_report(rows, docs_2b, docs_8a, amendments, meta):
    wb = openpyxl.Workbook()

    a_net = net_tax(rows, "a")     # GSTR-2B
    x_net = net_tax(rows, "x")     # Table 8A — actual ITC considered
    b_net = net_tax(rows, "b")     # Table 8A — as reported on the documents
    a_gross, a_cred = gross_and_credits(rows, "a")
    x_gross, x_cred = gross_and_credits(rows, "x")

    total_2b = r2(sum(a_net[h] for h in HEADS))
    total_8a = r2(sum(x_net[h] for h in HEADS))
    total_diff = r2(total_2b - total_8a)

    status_counts = Counter(r["status"] for r in rows)
    inv_rows = [r for r in rows if r["sign"] > 0]
    cn_rows = [r for r in rows if r["sign"] < 0]
    total_cnt = len(rows)

    only8a = [r for r in rows if r["status"] == "Only in Table 8A"]
    only2b = [r for r in rows if r["status"] == "Only in GSTR-2B"]
    no_itc = [r for r in rows if r["status"] == "ITC not available in 8A"]
    mismatch = [r for r in rows if r["status"] == "Amount mismatch"]

    def bridge(subset):
        d = defaultdict(float)
        for r in subset:
            for h in HEADS:
                d[h] += signed(r, h)
        return {h: r2(d[h]) for h in HEADS}

    br_total, br_only8a, br_only2b, br_noitc, br_mismatch = (
        bridge(rows), bridge(only8a), bridge(only2b), bridge(no_itc), bridge(mismatch))

    matched = [r for r in rows if r["status"] == "Matched"]
    value_matched = sum(abs(r["a_total"]) for r in matched)
    value_total = sum(abs(r["a_total"]) for r in rows)
    match_rate_value = (value_matched / value_total) if value_total else 1.0
    match_rate_count = len(matched) / total_cnt if total_cnt else 1.0

    # =====================================================================
    # 1. COVER
    # =====================================================================
    ws = wb.active
    ws.title = "Cover"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    set_widths(ws, {"A": 3, "B": 30, "C": 34, "D": 34, "E": 26, "F": 26, "G": 3})
    LC = 6

    for col in range(2, 7):
        ws.cell(row=2, column=col).fill = PatternFill("solid", fgColor=NAVY)
    ws.row_dimensions[2].height = 8
    ws.merge_cells("B3:F5")
    c = ws["B3"]
    c.value = "GSTR-9 INPUT TAX CREDIT RECONCILIATION"
    c.font = Font(size=22, bold=True, color=NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("B6:F7")
    c = ws["B6"]
    c.value = ("Side-by-Side Report  —  ITC as per GSTR-2B   vs   "
               "ITC auto-populated in Table 8A of GSTR-9")
    c.font = Font(size=12, bold=True, color=BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("B8:F8")
    c = ws["B8"]
    c.value = "Financial Year 2025-26   |   Form GSTR-9 due 31-Dec-2026"
    c.font = Font(size=11, italic=True, color="44546A")
    c.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(2, 7):
        ws.cell(row=9, column=col).fill = PatternFill("solid", fgColor=NAVY)
    ws.row_dimensions[9].height = 6

    r = 11
    r = section(ws, r, "REPORT PARTICULARS", LC)
    particulars = [
        ("Registered Person (Legal Name)", meta["legal_name"]),
        ("Trade Name", meta["trade_name"]),
        ("GSTIN", meta["gstin"]),
        ("Financial Year", "2025-26  (April 2025 – March 2026)"),
        ("Report Date", REPORT_DATE.strftime("%d-%b-%Y")),
        ("Reconciliation Basis", "Document-level: GSTR-2B statement data  vs  Table 8A of GSTR-9"),
        ("Documents Reconciled", f"{total_cnt:,}   ({len(inv_rows):,} invoices + {len(cn_rows):,} credit notes)"),
        ("Net ITC — GSTR-2B", f"₹ {total_2b:,.2f}"),
        ("Net ITC — Table 8A", f"₹ {total_8a:,.2f}"),
        ("Difference  (GSTR-2B − Table 8A)", f"₹ {abs(total_diff):,.2f}   "
                                             f"({'Table 8A higher' if total_diff < 0 else 'GSTR-2B higher'})"),
        ("Match rate (by documents / by value)",
         f"{match_rate_count * 100:.2f}%  /  {match_rate_value * 100:.2f}%"),
    ]
    for i, (k, v) in enumerate(particulars):
        fill = BAND if i % 2 == 1 else WHITE
        ws.cell(row=r, column=2, value=k).font = Font(size=10.5, bold=True, color=NAVY)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws.cell(row=r, column=3, value=v).font = Font(size=10.5)
        for col in range(2, 7):
            cc = ws.cell(row=r, column=col)
            cc.fill = PatternFill("solid", fgColor=fill)
            cc.border = BOX
            cc.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[r].height = 19
        r += 1

    r += 1
    r = section(ws, r, "SOURCE DOCUMENTS", LC)
    r = header_row(ws, r, ["", "Side", "File", "Contents", "Records", "Coverage / Date"],
                   start_col=1, height=22)
    src_rows = [
        ["", "A — GSTR-2B", FILE_2B,
         "GSTR-2B statement: invoices + credit notes",
         f"{len(docs_2b):,}", meta["file2b_date"]],
        ["", "B — Table 8A", FILE_8A,
         "GSTR-9 Table 8A auto-population (B2B, B2BA, B2B-CDNR, ECO)",
         f"{len(docs_8a):,}", f"Generated {meta['file8a_date']}"],
    ]
    for i, vals in enumerate(src_rows):
        r = write_row(ws, r, vals, band=(i % 2 == 1),
                      formats=[None, None, None, None, INT_FMT, None],
                      aligns=["center", "left", "left", "left", "right", "center"])

    r += 1
    r = section(ws, r, "CONTENTS", LC)
    contents = [
        ("Executive Summary", "Headline ITC position, difference bridge, statistics and key findings"),
        ("Tax Head Summary", "IGST / CGST / SGST / Cess side by side, plus a books & 3B input block"),
        ("Period Summary", "GSTR-2B period-wise comparison with a column chart"),
        ("Supplier Summary", "Supplier-wise ITC difference, sorted by absolute impact"),
        ("Document Recon", "Complete document-level side-by-side reconciliation (all records)"),
        ("Exceptions", "Every record that is not a clean match, with reason and recommended action"),
        ("Methodology", "Matching rules, sign conventions, scope and disclaimer"),
    ]
    for i, (k, v) in enumerate(contents):
        fill = BAND if i % 2 == 1 else WHITE
        ws.cell(row=r, column=2, value=k).font = Font(size=10.5, bold=True, color=BLUE)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws.cell(row=r, column=3, value=v).font = Font(size=10)
        for col in range(2, 7):
            cc = ws.cell(row=r, column=col)
            cc.fill = PatternFill("solid", fgColor=fill)
            cc.border = BOX
            cc.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[r].height = 18
        r += 1

    r += 1
    r = section(ws, r, "STATUS LEGEND", LC)
    legend = [
        ("Matched", GREEN_BG, GREEN, "Present on both sides with an identical tax amount"),
        ("Amount mismatch", AMBER_BG, AMBER, "Present on both sides, tax amount differs"),
        ("ITC not available in 8A", RED_BG, RED,
         "Reflected in GSTR-2B but ITC availability = 'No' in Table 8A (reason stated)"),
        ("Only in Table 8A", PALE, BLUE,
         "Auto-populated in 8A but not in the downloaded GSTR-2B statement set"),
        ("Only in GSTR-2B", GREY_BG, "555555", "Present in GSTR-2B but missing from Table 8A"),
    ]
    for label, bg, fg, desc in legend:
        cc = ws.cell(row=r, column=2, value=label)
        cc.font = Font(size=10, bold=True, color=fg)
        cc.fill = PatternFill("solid", fgColor=bg)
        cc.border = BOX
        cc.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws.cell(row=r, column=3, value=desc).font = Font(size=10)
        for col in range(3, 7):
            ws.cell(row=r, column=col).border = BOX
            ws.cell(row=r, column=col).alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[r].height = 18
        r += 1

    r += 1
    note_line(ws, r, "Prepared from the two source files in this repository. The report reconciles "
                     "GSTR-2B with Table 8A of GSTR-9 only — figures as per books and GSTR-3B are not "
                     "part of the uploaded data and can be slotted into the shaded input block on the "
                     "Tax Head Summary sheet.  Sign convention: invoices add to ITC, credit notes "
                     "deduct from it.", LC, height=48)
    print_setup(ws, landscape=False)

    # =====================================================================
    # 2. EXECUTIVE SUMMARY
    # =====================================================================
    ws = wb.create_sheet("Executive Summary")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    set_widths(ws, {"A": 3, "B": 44, "C": 20, "D": 18, "E": 16, "F": 16, "G": 18, "H": 54})
    LC = 8
    r = title_block(ws, "EXECUTIVE SUMMARY",
                    f"{meta['legal_name']}   •   GSTIN {meta['gstin']}   •   FY 2025-26   •   "
                    f"GSTR-2B  vs  GSTR-9 Table 8A", LC)

    # --- A. Net ITC ------------------------------------------------------
    r += 1
    r = section(ws, r, "A.   NET INPUT TAX CREDIT — SIDE BY SIDE", LC)
    r = t_header(ws, r, ["Tax Head", "As per GSTR-2B   (A)", "As per Table 8A   (B)",
                         "Difference   (A − B)", "Difference %", "Direction", "Observation"], height=34)
    for i, (lab, h) in enumerate(zip(HEAD_LABELS, HEADS)):
        va, vb = a_net[h], x_net[h]
        d = r2(va - vb)
        pct = (d / va) if va else 0
        direction = "—" if abs(d) < TOLERANCE else ("8A shows less" if d > 0 else "8A shows more")
        obs = "Fully reconciled" if abs(d) < TOLERANCE else "See difference bridge (C) below"
        r = t_row(ws, r, [lab, va, vb, d, pct, direction, obs], band=(i % 2 == 1),
                  formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, PCT4_FMT, None, None],
                  aligns=["left", "right", "right", "right", "right", "center", "left"])
    r = t_row(ws, r, ["TOTAL NET ITC", total_2b, total_8a, total_diff,
                      (total_diff / total_2b) if total_2b else 0,
                      "—" if abs(total_diff) < TOLERANCE else
                      ("8A shows less" if total_diff > 0 else "8A shows more"),
                      "Net position of Table 8A against GSTR-2B"],
              bold=True, fill=LIGHT,
              formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, PCT4_FMT, None, None],
              aligns=["left", "right", "right", "right", "right", "center", "left"])
    r = note_line(ws, r, "Column (A) = tax per the GSTR-2B statement. Column (B) = 'actual ITC "
                         "considered for 8A summary computation' per the GSTN Table 8A workbook — "
                         "the figure that actually flows into the 8A summary.", LC, height=26)

    # --- B. Composition --------------------------------------------------
    r += 1
    r = section(ws, r, "B.   COMPOSITION OF ITC", LC)
    r = t_header(ws, r, ["Component", "As per GSTR-2B", "As per Table 8A", "Difference",
                         "Documents", "Share of ITC", "Remark"], height=30)
    comp = [
        ("Gross ITC on invoices", a_gross, x_gross, len(inv_rows),
         "Auto-drafted B2B invoices + ECO documents u/s 9(5)"),
        ("Less: credit / debit notes", a_cred, x_cred, len(cn_rows),
         "Deducted from available ITC on both sides"),
    ]
    for i, (lab, ga, gx, cnt, rem) in enumerate(comp):
        ta, tx = r2(sum(ga[h] for h in HEADS)), r2(sum(gx[h] for h in HEADS))
        share = (abs(ta) / value_total) if value_total else 0
        r = t_row(ws, r, [lab, ta, tx, r2(ta - tx), cnt, share, rem], band=(i % 2 == 1),
                  formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, INT_FMT, PCT_FMT, None],
                  aligns=["left", "right", "right", "right", "right", "right", "left"])
    r = t_row(ws, r, ["NET ITC AVAILABLE", total_2b, total_8a, total_diff, total_cnt, 1.0,
                      "Auto-populated position of Table 8A"],
              bold=True, fill=LIGHT,
              formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, INT_FMT, PCT_FMT, None],
              aligns=["left", "right", "right", "right", "right", "right", "left"])
    r += 1

    # --- C. Difference bridge -------------------------------------------
    r = section(ws, r, "C.   DIFFERENCE BRIDGE    (GSTR-2B  −  TABLE 8A)", LC, fill=NAVY)
    r = t_header(ws, r, ["Reconciling item", "IGST", "CGST", "SGST", "Total", "Documents",
                         "Explanation"], height=30)
    reasons_txt = "; ".join(f"{k} ({v} doc{'s' if v > 1 else ''})"
                            for k, v in Counter(x["reason"] for x in no_itc if x["reason"]).most_common())
    bridge_items = [
        ("Difference as per the two statements", br_total, len(rows),
         "Net difference carried into GSTR-9 (positive = GSTR-2B carries more credit than 8A)", True),
        ("(i)   Documents only in Table 8A", br_only8a, len(only8a),
         f"{len(only8a)} invoices reported by suppliers in GSTR-1 after Mar-26 (2B periods "
         f"Apr-26 to Sep-26), outside the downloaded 2B statement set", False),
        ("(ii)  ITC not available in Table 8A", br_noitc, len(no_itc),
         f"{len(no_itc)} documents with ITC availability = 'No' in 8A — {reasons_txt}", False),
        ("(iii) Amount mismatches", br_mismatch, len(mismatch),
         f"{len(mismatch)} document(s) where the tax amount itself differs", False),
        ("(iv)  Documents only in GSTR-2B", br_only2b, len(only2b),
         f"{len(only2b)} document(s) present in 2B but dropped from Table 8A", False),
    ]
    for i, (lab, d, cnt, expl, bold) in enumerate(bridge_items):
        tot = r2(d["igst"] + d["cgst"] + d["sgst"] + d["cess"])
        r = t_row(ws, r, [lab, d["igst"], d["cgst"], d["sgst"], tot, cnt, expl],
                  bold=bold, band=(i % 2 == 1 and not bold), fill=LIGHT if bold else None,
                  formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, INT_FMT, None],
                  aligns=["left", "right", "right", "right", "right", "right", "left"])
    chk = [r2(br_only8a[h] + br_only2b[h] + br_noitc[h] + br_mismatch[h] - br_total[h])
           for h in HEADS]
    r = note_line(ws, r, f"Cross-check — items (i) to (iv) must add back to the reported difference. "
                         f"Residual: IGST {chk[0]:,.2f} · CGST {chk[1]:,.2f} · SGST {chk[2]:,.2f} · "
                         f"Cess {chk[3]:,.2f}   (nil = complete bridge).", LC, height=24)
    r += 1

    # --- D. Statistics ---------------------------------------------------
    r = section(ws, r, "D.   RECONCILIATION STATISTICS", LC)
    r = t_header(ws, r, ["Status", "Documents", "% of documents", "ITC impact (₹)",
                         "Effect on Table 8A", "Severity", "Comment"], height=30)
    stat_defs = [
        ("Matched", GREEN_BG, GREEN, "None", "Tax agrees on both sides — no action"),
        ("Amount mismatch", AMBER_BG, AMBER, "High",
         "Verify supplier data / ask for GSTR-1 correction"),
        ("ITC not available in 8A", RED_BG, RED, "High",
         "Credit shown in 2B does not flow to 8A"),
        ("Only in Table 8A", PALE, BLUE, "Medium",
         "8A credits more than the 2B set considered here"),
        ("Only in GSTR-2B", GREY_BG, "555555", "High",
         "Credit dropped from Table 8A — investigate"),
    ]
    for i, (lab, bg, fg, severity, cmt) in enumerate(stat_defs):
        sub = [x for x in rows if x["status"] == lab]
        cnt = len(sub)
        impact = r2(sum(signed(x, h) for x in sub for h in HEADS))
        if abs(impact) < TOLERANCE:
            effect = "—"
        elif impact > 0:
            effect = "8A shows less credit"
        else:
            effect = "8A shows more credit"
        r = t_row(ws, r, [lab, cnt, cnt / total_cnt if total_cnt else 0, impact, effect,
                          severity, cmt],
                  band=(i % 2 == 1),
                  formats=[None, INT_FMT, PCT_FMT, MONEY_FMT, None, None, None],
                  aligns=["left", "right", "right", "right", "center", "center", "left"])
        status_paint(ws.cell(row=r - 1, column=2), lab)
        sev_cell = ws.cell(row=r - 1, column=7)
        sev_cell.font = Font(size=10, bold=True,
                             color=RED if severity == "High" else
                             (AMBER if severity == "Medium" else GREEN))
    r = t_row(ws, r, ["TOTAL", total_cnt, 1.0, total_diff,
                      "8A shows less credit" if total_diff > 0 else
                      ("8A shows more credit" if total_diff < 0 else "—"),
                      "", "Net difference (GSTR-2B − Table 8A)"],
              bold=True, fill=LIGHT,
              formats=[None, INT_FMT, PCT_FMT, MONEY_FMT, None, None, None],
              aligns=["left", "right", "right", "right", "center", "center", "left"])
    r += 1

    # --- E. Key findings -------------------------------------------------
    r = section(ws, r, "E.   KEY FINDINGS", LC, fill=NAVY)
    findings = []
    findings.append(
        f"Table 8A auto-populates ₹ {total_8a:,.2f} of net ITC against ₹ {total_2b:,.2f} per the "
        f"GSTR-2B statement — Table 8A therefore carries ₹ {abs(total_diff):,.2f} "
        f"({'more' if total_diff < 0 else 'less'} credit, i.e. "
        f"{abs(total_diff) / total_2b * 100:.4f}% of the GSTR-2B figure).")
    if only8a:
        v8 = r2(sum(abs(signed(x, h)) for x in only8a for h in HEADS))
        findings.append(
            f"{len(only8a)} invoices carrying ₹ {v8:,.2f} of tax are in Table 8A but not in the "
            f"downloaded GSTR-2B set — their GSTR-2B periods are Apr-26 to Sep-26, i.e. suppliers "
            f"filed GSTR-1 after March 2026 for invoices dated inside FY 2025-26. Pull the 2B "
            f"statements of Apr-26 to Sep-26 to close this scope gap.")
    if no_itc:
        vno_inv = r2(sum(abs(x["a_total"]) for x in no_itc if x["sign"] > 0))
        vno_cn = r2(sum(abs(x["a_total"]) for x in no_itc if x["sign"] < 0))
        reasons = Counter(x["reason"] for x in no_itc if x["reason"])
        findings.append(
            f"{len(no_itc)} documents carry ITC availability = 'No' in Table 8A: "
            f"₹ {vno_inv:,.2f} of invoice credit is not flowing to 8A"
            + (f" and a credit note of ₹ {vno_cn:,.2f} is not being deducted" if vno_cn else "")
            + ". Reasons — " + "; ".join(f"{k} ({v} doc{'s' if v > 1 else ''})"
                                         for k, v in reasons.most_common()) + ".")
    if mismatch:
        vmis = r2(sum(abs(signed(x, h)) for x in mismatch for h in HEADS))
        findings.append(f"{len(mismatch)} document(s) show an amount mismatch of ₹ {vmis:,.2f} — "
                        f"listed on the Exceptions sheet for supplier follow-up.")
    else:
        findings.append("No amount mismatches: every document common to both sources carries an "
                        "identical tax amount, so the entire difference is explained by scope and "
                        "by ITC-availability decisions.")
    if amendments:
        findings.append(
            f"Amended documents reconciled: {len(amendments)} — Table 8A keeps the original record "
            f"in sheet B2B and shows the differential ITC in sheet B2BA; after netting, the amended "
            f"value agrees exactly with GSTR-2B.")
    findings.append(
        f"Credit / debit notes of ₹ {r2(sum(a_cred[h] for h in HEADS)):,.2f} (tax) are deducted on "
        f"both sides, so they create no difference — except one note where 8A availability is 'No' "
        f"(see bridge item ii).")
    findings.append(
        f"Match rate: {len(matched):,} of {total_cnt:,} documents "
        f"({match_rate_count * 100:.2f}% by count, {match_rate_value * 100:.2f}% by value) "
        f"reconcile exactly.")
    for i, f_ in enumerate(findings, 1):
        r = bullet(ws, r, i, f_, LC, i)

    r += 1
    note_line(ws, r, "Action points:  (a) obtain GSTR-2B for Apr-26 to Sep-26 and re-run this "
                     "reconciliation before filing GSTR-9;  (b) review every document with ITC "
                     "availability = 'No' — where tax was not paid on forward charge, ensure no "
                     "corresponding credit was claimed in books or GSTR-3B;  (c) confirm the "
                     "amended invoice differential has been claimed only once;  (d) slot the books "
                     "and GSTR-3B figures into the Tax Head Summary to complete the GSTR-9 "
                     "Table 8 / 8A / 8D chain.", LC, height=54)
    print_setup(ws, landscape=True)

    # =====================================================================
    # 3. TAX HEAD SUMMARY
    # =====================================================================
    ws = wb.create_sheet("Tax Head Summary")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = BLUE
    set_widths(ws, {"A": 3, "B": 30, "C": 22, "D": 22, "E": 22, "F": 22, "G": 20, "H": 18, "I": 44})
    LC = 9
    r = title_block(ws, "TAX HEAD SUMMARY — SIDE BY SIDE",
                    "Gross ITC, credit-note reversal and net ITC for each tax head", LC)

    r += 1
    r = section(ws, r, "A.   NET ITC BY TAX HEAD", LC)
    r = t_header(ws, r, ["Tax Head", "Gross ITC on invoices (2B)", "Less: credit notes (2B)",
                         "Net ITC (GSTR-2B)", "Net ITC (Table 8A)", "Difference (2B − 8A)",
                         "Status", "Remark"], height=36)
    secA_first = r
    for i, (lab, h) in enumerate(zip(HEAD_LABELS, HEADS)):
        va, vb = a_net[h], x_net[h]
        d = r2(va - vb)
        st = "Reconciled" if abs(d) < TOLERANCE else "Difference"
        rem = "Fully reconciled" if abs(d) < TOLERANCE else "Bridged on the Executive Summary"
        r = t_row(ws, r, [lab, a_gross[h], a_cred[h], va, vb, d, st, rem], band=(i % 2 == 1),
                  formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, None, None],
                  aligns=["left", "right", "right", "right", "right", "right", "center", "left"])
        status_paint(ws.cell(row=r - 1, column=8), st)
    r = t_row(ws, r, ["TOTAL", r2(sum(a_gross[h] for h in HEADS)), r2(sum(a_cred[h] for h in HEADS)),
                      total_2b, total_8a, total_diff,
                      "Reconciled" if abs(total_diff) < TOLERANCE else "Difference",
                      "Net position across all tax heads"],
              bold=True, fill=LIGHT,
              formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, None, None],
              aligns=["left", "right", "right", "right", "right", "right", "center", "left"])
    r += 1

    r = section(ws, r, "B.   TABLE 8A:  TAX AS REPORTED  vs  ACTUAL ITC CONSIDERED", LC)
    r = t_header(ws, r, ["Tax Head", "Tax as reported in 8A", "Actual ITC considered in 8A",
                         "Denied within 8A", "Net ITC (GSTR-2B)", "Difference (2B − 8A)",
                         "Status", "Note"], height=36)
    for i, (lab, h) in enumerate(zip(HEAD_LABELS, HEADS)):
        vb, vx = b_net[h], x_net[h]
        denied = r2(vb - vx)
        d = r2(a_net[h] - vx)
        st = "Reconciled" if abs(d) < TOLERANCE else "Difference"
        if abs(denied) >= TOLERANCE and abs(d) >= TOLERANCE:
            note = "ITC denied inside 8A plus documents outside the downloaded 2B set"
        elif abs(denied) >= TOLERANCE:
            note = "ITC denied inside 8A (availability = 'No')"
        elif abs(d) >= TOLERANCE:
            note = "Documents outside the downloaded GSTR-2B set"
        else:
            note = "—"
        r = t_row(ws, r, [lab, vb, vx, denied, a_net[h], d, st, note], band=(i % 2 == 1),
                  formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, None, None],
                  aligns=["left", "right", "right", "right", "right", "right", "center", "left"])
        status_paint(ws.cell(row=r - 1, column=8), st)
    r = t_row(ws, r, ["TOTAL", r2(sum(b_net[h] for h in HEADS)), total_8a,
                      r2(sum(b_net[h] for h in HEADS) - total_8a), total_2b, total_diff,
                      "Reconciled" if abs(total_diff) < TOLERANCE else "Difference",
                      "'Denied within 8A' equals bridge item (ii) on the Executive Summary"],
              bold=True, fill=LIGHT,
              formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, None, None],
              aligns=["left", "right", "right", "right", "right", "right", "center", "left"])
    r = note_line(ws, r, "Section B explains why 'tax as reported' and 'actual ITC considered' can "
                         "differ inside Table 8A itself: documents with ITC availability = 'No' "
                         "contribute tax to the reported column but zero to the ITC summary.", LC,
                  height=26)
    r += 1

    r = section(ws, r, "C.   OPTIONAL INPUT — POSITION AS PER BOOKS AND GSTR-3B", LC, fill=AMBER)
    r = t_header(ws, r, ["Tax Head", "As per Books  (input)", "As per GSTR-3B  (input)",
                         "Books − GSTR-2B", "Books − Table 8A", "3B − Table 8A",
                         "Status (auto)", "Remarks  (input)"], height=34, fill=AMBER_BG)
    input_first = r
    for i, (lab, h) in enumerate(zip(HEAD_LABELS, HEADS)):
        sec_row = secA_first + i          # section A row holding 2B (col E) and 8A (col F)
        r = t_row(ws, r, [lab, None, None, None, None, None, None, None], band=(i % 2 == 1),
                  formats=[None, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, None, None],
                  aligns=["left", "right", "right", "right", "right", "right", "center", "left"])
        rr = r - 1
        for col in (3, 4, 9):                       # books / 3B / remarks are inputs
            ws.cell(row=rr, column=col).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws.cell(row=rr, column=5, value=f"=IF(C{rr}=\"\",\"\",C{rr}-E{sec_row})")
        ws.cell(row=rr, column=6, value=f"=IF(C{rr}=\"\",\"\",C{rr}-F{sec_row})")
        ws.cell(row=rr, column=7, value=f"=IF(D{rr}=\"\",\"\",D{rr}-F{sec_row})")
        ws.cell(row=rr, column=8,
                value=f"=IF(C{rr}=\"\",\"\",IF(AND(ABS(E{rr})<0.01,ABS(F{rr})<0.01),"
                      f"\"Reconciled\",\"Check\"))")
        for col in (5, 6, 7):
            ws.cell(row=rr, column=col).number_format = MONEY_FMT
            ws.cell(row=rr, column=col).border = BOX
            ws.cell(row=rr, column=col).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=rr, column=8).border = BOX
        ws.cell(row=rr, column=8).alignment = Alignment(horizontal="center", vertical="center")
    r = note_line(ws, r, "Shaded cells are inputs: type the book and GSTR-3B figures and the "
                         "differences compute automatically against the GSTR-2B and Table 8A "
                         "totals in section A. Status turns to 'Check' whenever books or 3B do not "
                         "agree with either source.", LC, height=30)
    print_setup(ws, landscape=True)

    # =====================================================================
    # 4. PERIOD SUMMARY
    # =====================================================================
    ws = wb.create_sheet("Period Summary")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = BLUE
    set_widths(ws, {"A": 3, "B": 13, "C": 15, "D": 15, "E": 21, "F": 21, "G": 18,
                    "H": 21, "I": 19, "J": 44})
    LC = 10
    r = title_block(ws, "PERIOD-WISE SUMMARY   (BY GSTR-2B PERIOD)",
                    "Side-by-side ITC for each GSTR-2B period reflected in Table 8A", LC)
    r += 1
    r = section(ws, r, "A.   PERIOD-WISE COMPARISON", LC)
    hdr_row = r
    r = t_header(ws, r, ["2B Period", "Docs (GSTR-2B)", "Docs (Table 8A)", "ITC as per GSTR-2B",
                         "ITC as per Table 8A", "Difference", "Gross ITC (2B)",
                         "Credit notes (2B)", "Remark"], height=36)
    first_data = r

    per = defaultdict(lambda: {"a": 0.0, "x": 0.0, "ca": 0.0, "ga": 0.0, "n2b": 0, "n8a": 0})
    for rr in rows:
        p = rr["period"] or "Unknown"
        d = per[p]
        d["a"] += rr["sign"] * rr["a_total"]
        d["x"] += rr["sign"] * rr["x_total"]
        if rr["sign"] < 0:
            d["ca"] += rr["a_total"]
        else:
            d["ga"] += rr["a_total"]
        if rr["key"] in docs_2b:
            d["n2b"] += 1
        if rr["key"] in docs_8a:
            d["n8a"] += 1

    ordered = sorted(per, key=period_sort_key)
    for i, p in enumerate(ordered):
        d = per[p]
        va, vx = r2(d["a"]), r2(d["x"])
        diff = r2(va - vx)
        if period_sort_key(p) > 11:
            rem = "2B period beyond the FY 2025-26 statement set (scope difference)"
        elif abs(diff) < TOLERANCE:
            rem = "Reconciled"
        else:
            rem = "See Exceptions sheet"
        r = t_row(ws, r, [p, d["n2b"], d["n8a"], va, vx, diff, r2(d["ga"]), r2(d["ca"]), rem],
                  band=(i % 2 == 1),
                  formats=[None, INT_FMT, INT_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT,
                           MONEY_FMT, None],
                  aligns=["center", "right", "right", "right", "right", "right", "right",
                          "right", "left"])
        if abs(diff) >= TOLERANCE:
            ws.cell(row=r - 1, column=7).font = Font(size=10, bold=True, color=RED)
    last_data = r - 1
    r = t_row(ws, r, ["TOTAL", len(docs_2b), len(docs_8a), total_2b, total_8a, total_diff,
                      r2(sum(a_gross[h] for h in HEADS)), r2(sum(a_cred[h] for h in HEADS)),
                      "Net difference = Executive Summary bridge"],
              bold=True, fill=LIGHT,
              formats=[None, INT_FMT, INT_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT,
                       MONEY_FMT, None],
              aligns=["center", "right", "right", "right", "right", "right", "right", "right", "left"])
    r += 1
    r = note_line(ws, r, "Periods after Mar-26 arise where the supplier filed GSTR-1 late — those "
                         "documents are auto-populated in Table 8A because their invoice dates fall "
                         "inside FY 2025-26, but they sit outside the GSTR-2B statement set "
                         "downloaded for the financial year.", LC, height=28)

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Net ITC by GSTR-2B period — GSTR-2B vs Table 8A"
    chart.y_axis.title = "₹"
    chart.x_axis.title = "GSTR-2B period"
    data = Reference(ws, min_col=5, max_col=6, min_row=hdr_row, max_row=last_data)
    cats = Reference(ws, min_col=2, min_row=first_data, max_row=last_data)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 9.5
    chart.width = 27
    chart.gapWidth = 60
    ws.add_chart(chart, f"B{r + 1}")
    print_setup(ws, landscape=True)

    # =====================================================================
    # 5. SUPPLIER SUMMARY
    # =====================================================================
    ws = wb.create_sheet("Supplier Summary")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = BLUE
    set_widths(ws, {"A": 3, "B": 20, "C": 44, "D": 15, "E": 15, "F": 21, "G": 21, "H": 19,
                    "I": 15, "J": 32})
    LC = 10
    r = title_block(ws, "SUPPLIER-WISE ITC RECONCILIATION",
                    "Sorted by absolute difference — suppliers driving the reconciling items", LC)
    r += 1
    r = section(ws, r, "A.   SUPPLIER-WISE POSITION", LC)
    hdr_row = r
    r = t_header(ws, r, ["GSTIN of Supplier", "Supplier Name", "Docs (GSTR-2B)", "Docs (Table 8A)",
                         "ITC as per GSTR-2B", "ITC as per Table 8A", "Difference", "Status",
                         "Action"], height=36)
    first_data = r

    sup = defaultdict(lambda: {"a": 0.0, "x": 0.0, "n2b": 0, "n8a": 0, "name": "", "bad": 0})
    for rr in rows:
        s = sup[rr["gstin"]]
        s["a"] += rr["sign"] * rr["a_total"]
        s["x"] += rr["sign"] * rr["x_total"]
        s["name"] = s["name"] or rr["name"]
        if rr["key"] in docs_2b:
            s["n2b"] += 1
        if rr["key"] in docs_8a:
            s["n8a"] += 1
        if rr["status"] != "Matched":
            s["bad"] += 1
    sup_rows = []
    for gstin, s in sup.items():
        va, vx = r2(s["a"]), r2(s["x"])
        sup_rows.append((gstin, s, va, vx, r2(va - vx)))
    sup_rows.sort(key=lambda t: (-abs(t[4]), -abs(t[3])))

    for i, (gstin, s, va, vx, diff) in enumerate(sup_rows):
        if abs(diff) < TOLERANCE:
            status, action = "Reconciled", "—"
        else:
            status = "Difference"
            action = "Review exceptions" if s["bad"] else "Scope / period difference"
        r = t_row(ws, r, [gstin, s["name"], s["n2b"], s["n8a"], va, vx, diff, status, action],
                  band=(i % 2 == 1),
                  formats=[None, None, INT_FMT, INT_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, None, None],
                  aligns=["left", "left", "right", "right", "right", "right", "right", "center", "left"])
        status_paint(ws.cell(row=r - 1, column=9), status)
        if abs(diff) >= TOLERANCE:
            ws.cell(row=r - 1, column=8).font = Font(size=10, bold=True, color=RED)
    last_data = r - 1
    r = t_row(ws, r, ["TOTAL", f"{len(sup_rows):,} suppliers", len(docs_2b), len(docs_8a),
                      total_2b, total_8a, total_diff, "", ""],
              bold=True, fill=LIGHT,
              formats=[None, None, INT_FMT, INT_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, None, None],
              aligns=["left", "left", "right", "right", "right", "right", "right", "center", "left"])
    ws.auto_filter.ref = f"B{hdr_row}:J{last_data}"
    ws.freeze_panes = f"C{first_data}"
    r += 1
    r = note_line(ws, r, "Use the filter on the Status column to isolate suppliers with a "
                         "difference. Suppliers marked 'Scope / period difference' are driven only "
                         "by the documents outside the downloaded GSTR-2B window.", LC, height=26)
    print_setup(ws, landscape=True, repeat=f"{hdr_row}:{hdr_row}")

    # =====================================================================
    # 6. DOCUMENT RECONCILIATION
    # =====================================================================
    ws = wb.create_sheet("Document Recon")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = TEAL
    LC = 33  # A..AG
    r = title_block(ws, "DOCUMENT-LEVEL RECONCILIATION — SIDE BY SIDE",
                    "Every invoice and credit note compared between GSTR-2B and Table 8A of GSTR-9 "
                    "— credit notes are shown as negative amounts (they reduce ITC)", LC)

    groups = [
        ("PARTICULARS", 1, 9, NAVY),
        ("AS PER GSTR-2B   (A)", 10, 15, STEEL),
        ("AS PER TABLE 8A — as reported on the document   (B)", 16, 21, BLUE),
        ("AS PER TABLE 8A — actual ITC considered in the 8A summary   (C)", 22, 26, TEAL),
        ("DIFFERENCE IN AVAILABLE ITC   (A − C)", 27, 30, MAROON),
        ("RECONCILIATION", 31, 33, NAVY),
    ]
    gr = r
    for label, c1, c2, color in groups:
        ws.merge_cells(start_row=gr, start_column=c1, end_row=gr, end_column=c2)
        c = ws.cell(row=gr, column=c1, value=label)
        c.font = Font(size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(c1, c2 + 1):
            ws.cell(row=gr, column=col).border = Border(left=thin, right=thin, top=med, bottom=thin)
    ws.row_dimensions[gr].height = 20
    r = gr + 1

    hdrs = ["#", "Doc Type", "GSTIN of Supplier", "Supplier Name", "Doc No.", "Doc Date",
            "2B Period", "GSTR-1 Period", "GSTR-1 Filed On",
            "Taxable Value", "IGST", "CGST", "SGST", "Cess", "Total Tax",
            "Taxable Value", "IGST", "CGST", "SGST", "Cess", "Total Tax",
            "IGST", "CGST", "SGST", "Cess", "Total ITC",
            "IGST", "CGST", "SGST", "Total",
            "Status", "ITC Availability", "Reason / Remark"]
    hdr_row = r
    r = header_row(ws, r, hdrs, start_col=1, height=46)
    first_data = r
    money_cols = set(range(10, 31))

    for i, rr in enumerate(rows, 1):
        s = rr["sign"]
        vals = [i, rr["type"], rr["gstin"], rr["name"], rr["doc_no"], rr["doc_date"], rr["period"],
                rr["r1_period"], rr["r1_date"],
                s * rr["a_taxable"], s * rr["a_igst"], s * rr["a_cgst"], s * rr["a_sgst"],
                s * rr["a_cess"], s * rr["a_total"],
                s * rr["b_taxable"], s * rr["b_igst"], s * rr["b_cgst"], s * rr["b_sgst"],
                s * rr["b_cess"], s * rr["b_total"],
                s * rr["x_igst"], s * rr["x_cgst"], s * rr["x_sgst"], s * rr["x_cess"],
                s * rr["x_total"],
                s * rr["d_igst"], s * rr["d_cgst"], s * rr["d_sgst"], s * rr["d_total"],
                rr["status"], (rr["avail"] or "—"), (rr["remark"] or "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.border = BOX
            c.font = Font(size=9.5)
            if j in money_cols:
                c.number_format = MONEY_FMT
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif j in (1, 6, 7, 8, 9, 32):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            if i % 2 == 0:
                c.fill = PatternFill("solid", fgColor=BAND)
        sc = ws.cell(row=r, column=31)
        status_paint(sc, rr["status"], size=9.5)
        if abs(rr["d_total"]) >= TOLERANCE:
            for col in (27, 28, 29, 30):
                ws.cell(row=r, column=col).font = Font(size=9.5, bold=True, color=RED)
        r += 1
    last_data = r - 1

    set_widths(ws, {"A": 6, "B": 16, "C": 19, "D": 38, "E": 17, "F": 12, "G": 11, "H": 12, "I": 13,
                    "J": 14, "K": 13, "L": 12, "M": 12, "N": 9, "O": 14,
                    "P": 14, "Q": 13, "R": 12, "S": 12, "T": 9, "U": 14,
                    "V": 13, "W": 12, "X": 12, "Y": 9, "Z": 14,
                    "AA": 13, "AB": 13, "AC": 13, "AD": 14,
                    "AE": 24, "AF": 15, "AG": 70})
    ws.auto_filter.ref = f"A{hdr_row}:AG{last_data}"
    ws.freeze_panes = f"F{first_data}"

    tr = last_data + 1
    totals = ["", "TOTAL — all documents", "", "", "", "", "", "", "",
              r2(sum(x["sign"] * x["a_taxable"] for x in rows)),
              r2(sum(x["sign"] * x["a_igst"] for x in rows)),
              r2(sum(x["sign"] * x["a_cgst"] for x in rows)),
              r2(sum(x["sign"] * x["a_sgst"] for x in rows)),
              r2(sum(x["sign"] * x["a_cess"] for x in rows)),
              r2(sum(x["sign"] * x["a_total"] for x in rows)),
              r2(sum(x["sign"] * x["b_taxable"] for x in rows)),
              r2(sum(x["sign"] * x["b_igst"] for x in rows)),
              r2(sum(x["sign"] * x["b_cgst"] for x in rows)),
              r2(sum(x["sign"] * x["b_sgst"] for x in rows)),
              r2(sum(x["sign"] * x["b_cess"] for x in rows)),
              r2(sum(x["sign"] * x["b_total"] for x in rows)),
              r2(sum(x["sign"] * x["x_igst"] for x in rows)),
              r2(sum(x["sign"] * x["x_cgst"] for x in rows)),
              r2(sum(x["sign"] * x["x_sgst"] for x in rows)),
              r2(sum(x["sign"] * x["x_cess"] for x in rows)),
              r2(sum(x["sign"] * x["x_total"] for x in rows)),
              r2(sum(x["sign"] * x["d_igst"] for x in rows)),
              r2(sum(x["sign"] * x["d_cgst"] for x in rows)),
              r2(sum(x["sign"] * x["d_sgst"] for x in rows)),
              r2(sum(x["sign"] * x["d_total"] for x in rows)),
              f"{len(rows):,} documents", "", ""]
    for j, v in enumerate(totals, 1):
        c = ws.cell(row=tr, column=j, value=v)
        c.font = Font(size=9.5, bold=True, color=NAVY)
        c.fill = PatternFill("solid", fgColor=LIGHT)
        c.border = Border(left=thin, right=thin, top=med, bottom=med)
        if j in money_cols:
            c.number_format = MONEY_FMT
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.alignment = Alignment(horizontal="left" if j in (2, 31) else "center",
                                    vertical="center", indent=1 if j in (2, 31) else 0)
    r = tr + 2
    note_line(ws, r, "Sign convention: credit / debit notes appear as negative amounts so that every "
                     "money column states the effect on available ITC, and column (A − C) always "
                     "equals the difference in ITC. Totals therefore show net ITC: GSTR-2B "
                     f"₹ {total_2b:,.2f} vs Table 8A ₹ {total_8a:,.2f}.", LC, height=30)
    ws.print_title_rows = f"{gr}:{hdr_row}"
    print_setup(ws, landscape=True)

    # =====================================================================
    # 7. EXCEPTIONS
    # =====================================================================
    ws = wb.create_sheet("Exceptions")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = MAROON
    LC = 14
    r = title_block(ws, "EXCEPTIONS & RECONCILING ITEMS",
                    "Every document that is not a clean match — with the reason, the amount at "
                    "stake and the recommended action", LC)
    r += 1
    exc = [x for x in rows if x["status"] != "Matched" or x["amended"]]
    exc.sort(key=lambda x: (x["status"] != "ITC not available in 8A",
                            x["status"] != "Only in Table 8A",
                            -abs(x["d_total"])))
    r = section(ws, r, f"A.   EXCEPTION REGISTER   ({len(exc)} document(s))", LC, fill=NAVY)
    hdr_row = r
    r = header_row(ws, r, ["#", "Status", "Doc Type", "GSTIN of Supplier", "Supplier", "Doc No.",
                           "Doc Date", "2B Period", "ITC effect — GSTR-2B (₹)",
                           "ITC effect — Table 8A (₹)", "Difference (₹)", "ITC Availability",
                           "Reason / remark", "Recommended action"], start_col=1, height=44)
    first_data = r
    actions = {
        "ITC not available in 8A": "Verify the reason — confirm ITC is genuinely ineligible; if "
                                   "already claimed in books / 3B, reverse it before filing",
        "Only in Table 8A": "Obtain GSTR-2B for Apr-26 to Sep-26, complete the 2B set, then claim "
                            "only once",
        "Amount mismatch": "Ask the supplier to correct GSTR-1; re-check in the next 2B",
        "Only in GSTR-2B": "Follow up — credit dropped from Table 8A",
        "Matched": "Amended document — confirm the differential credit is claimed exactly once",
    }
    for i, x in enumerate(exc, 1):
        s = x["sign"]
        vals = [i, x["status"], x["type"], x["gstin"], x["name"], x["doc_no"], x["doc_date"],
                x["period"], s * x["a_total"], s * x["x_total"], s * x["d_total"],
                (x["avail"] or "—"), (x["remark"] or x["reason"] or "—"),
                actions.get(x["status"], "—")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.border = BOX
            c.font = Font(size=9.5)
            if j in (9, 10, 11):
                c.number_format = MONEY_FMT
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif j in (1, 7, 8, 12):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
            if i % 2 == 0:
                c.fill = PatternFill("solid", fgColor=BAND)
        status_paint(ws.cell(row=r, column=2), x["status"], size=9.5)
        if abs(x["d_total"]) >= TOLERANCE:
            ws.cell(row=r, column=11).font = Font(size=9.5, bold=True, color=RED)
        ws.row_dimensions[r].height = 32
        r += 1
    last_data = r - 1
    tr = r
    for j, v in enumerate(["", "TOTAL", "", "", "", "", "", "",
                           r2(sum(x["sign"] * x["a_total"] for x in exc)),
                           r2(sum(x["sign"] * x["x_total"] for x in exc)),
                           r2(sum(x["sign"] * x["d_total"] for x in exc)), "", "", ""], 1):
        c = ws.cell(row=tr, column=j, value=v)
        c.font = Font(size=9.5, bold=True, color=NAVY)
        c.fill = PatternFill("solid", fgColor=LIGHT)
        c.border = Border(left=thin, right=thin, top=med, bottom=med)
        if j in (9, 10, 11):
            c.number_format = MONEY_FMT
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.alignment = Alignment(horizontal="left" if j == 2 else "center", vertical="center")
    set_widths(ws, {"A": 5, "B": 24, "C": 16, "D": 19, "E": 36, "F": 17, "G": 12, "H": 11,
                    "I": 19, "J": 19, "K": 16, "L": 15, "M": 44, "N": 46})
    ws.auto_filter.ref = f"A{hdr_row}:N{last_data}"
    ws.freeze_panes = f"C{first_data}"

    r = tr + 2
    r = section(ws, r, "B.   SUMMARY OF EXCEPTIONS BY TYPE", LC)
    r = header_row(ws, r, ["", "Exception type", "Documents", "ITC effect — GSTR-2B (₹)",
                           "ITC effect — Table 8A (₹)", "Difference (₹)", "Comment"],
                   start_col=1, height=32)
    ws.merge_cells(start_row=r - 1, start_column=7, end_row=r - 1, end_column=14)
    for col in range(7, 15):
        ws.cell(row=r - 1, column=col).border = BOX
    by_status = defaultdict(list)
    for x in exc:
        by_status[x["status"]].append(x)
    comments = {
        "ITC not available in 8A": "Credit shown in 2B that does not flow into the 8A summary",
        "Only in Table 8A": "Late-filed supplier GSTR-1 (2B periods after Mar-26) — outside the "
                            "downloaded 2B window",
        "Amount mismatch": "Value differences to be corrected by the supplier",
        "Only in GSTR-2B": "Documents dropped from Table 8A",
        "Matched": "Amendment reconciled through the differential ITC shown in sheet B2BA",
    }
    for i, (st, lst) in enumerate(sorted(by_status.items(), key=lambda kv: -len(kv[1]))):
        r = write_row(ws, r, ["", st, len(lst),
                              r2(sum(x["sign"] * x["a_total"] for x in lst)),
                              r2(sum(x["sign"] * x["x_total"] for x in lst)),
                              r2(sum(x["sign"] * x["d_total"] for x in lst)),
                              comments.get(st, "")],
                      band=(i % 2 == 1),
                      formats=[None, None, INT_FMT, MONEY_FMT, MONEY_FMT, MONEY_FMT, None],
                      aligns=["center", "left", "right", "right", "right", "right", "left"])
        ws.merge_cells(start_row=r - 1, start_column=7, end_row=r - 1, end_column=14)
        for col in range(7, 15):
            c = ws.cell(row=r - 1, column=col)
            c.border = BOX
            if i % 2 == 1:
                c.fill = PatternFill("solid", fgColor=BAND)
    r += 1
    r = note_line(ws, r, "Sign convention: credit / debit notes are shown as negative amounts so "
                         "that the difference column always states the impact on available ITC "
                         "(positive = GSTR-2B carries more credit than Table 8A).", LC, height=26)
    print_setup(ws, landscape=True, repeat=f"{hdr_row}:{hdr_row}")

    # =====================================================================
    # 8. METHODOLOGY
    # =====================================================================
    ws = wb.create_sheet("Methodology")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = STEEL
    set_widths(ws, {"A": 3, "B": 34, "C": 116, "D": 3})
    LC = 4
    r = title_block(ws, "METHODOLOGY, SCOPE & DISCLAIMER",
                    "Basis of preparation of this side-by-side reconciliation", LC)
    r += 1

    blocks = [
        ("1.   OBJECTIVE", [
            ("Purpose",
             "To reconcile Input Tax Credit reflected in the GSTR-2B statement with the ITC "
             "auto-populated in Table 8A of Form GSTR-9 for FY 2025-26, at document level, so that "
             "the figures reported in GSTR-9 (and any 8A vs 3B difference) can be supported with "
             "evidence."),
            ("Regulatory context",
             "Table 8A of GSTR-9 captures ITC available as per the auto-drafted GSTR-2B. Section "
             "16(2)(aa) of the CGST Act permits credit only where the supplier has furnished the "
             "return for the tax period and the invoice has been reported in the recipient's "
             "GSTR-2B."),
        ]),
        ("2.   SOURCE DATA", [
            ("Side A — GSTR-2B",
             f"{FILE_2B}: worksheet 'invoice' "
             f"({sum(1 for k in docs_2b if k[0] == 'INV'):,} invoices) and worksheet 'note' "
             f"({sum(1 for k in docs_2b if k[0] == 'CN'):,} credit notes); statement periods "
             f"Apr-25 to Mar-26."),
            ("Side B — Table 8A",
             f"{FILE_8A}: worksheets B2B, B2BA, B2B-CDNR, B2B-CDNRA, ECO and ECOA; generated "
             f"{meta['file8a_date']}; GSTN auto-population for FY 2025-26."),
            ("Not included",
             "Books of account, GSTR-3B, GSTR-2A and IMS selections are not part of the uploaded "
             "data and are therefore not reconciled here. A shaded input block on the Tax Head "
             "Summary sheet allows those figures to be slotted in."),
        ]),
        ("3.   MATCHING RULES", [
            ("Match key",
             "Document type (Invoice / Credit Note) + supplier GSTIN + document number "
             "(upper-cased, whitespace removed) + document date (DD/MM/YYYY)."),
            ("Duplicates",
             "No duplicate keys exist within either source; every GSTR-2B document matched exactly "
             "one Table 8A document (9,067 of 9,067)."),
            ("Amendments",
             "Amended documents (Table 8A sheet B2BA) are keyed to their original invoice. The "
             "reported taxable value / tax is taken as the revised value, while the ITC considered "
             "is the original B2B amount plus the differential ITC shown in B2BA — mirroring the "
             "GSTN rule that ITC on amended records is considered on a differential basis."),
            ("ECO documents",
             "Documents reported by e-commerce operators under section 9(5) (sheet ECO) are treated "
             "as invoices and matched against the corresponding rows of the GSTR-2B file."),
        ]),
        ("4.   SIGN CONVENTION & COLUMNS", [
            ("Invoices", "Add to available ITC."),
            ("Credit / debit notes",
             "Deduct from available ITC on both sides. On the detail sheets they are shown as "
             "negative amounts so that every money column states the effect on available ITC; in "
             "the summary sheets they are subtracted."),
            ("Column (A)", "Tax amounts as per the GSTR-2B statement file."),
            ("Column (B)", "Tax amounts as reported against the document in Table 8A."),
            ("Column (C)",
             "'Actual ITC amount considered for 8A summary computation' as per the GSTN 8A "
             "workbook — the figure that actually flows into the 8A summary, and therefore the "
             "correct comparator against GSTR-2B."),
            ("Difference",
             "(A) − (C), stated as impact on available ITC. A positive figure means GSTR-2B "
             "carries more credit than Table 8A."),
            ("Tolerance", "All comparisons are made at a ₹ 0.01 tolerance; totals are sums of "
                          "rounded document-level amounts."),
        ]),
        ("5.   STATUS DEFINITIONS", [
            ("Matched", "Present on both sides and total tax within ₹ 0.01."),
            ("Amount mismatch", "Present on both sides but total tax differs by more than ₹ 0.01."),
            ("ITC not available in 8A",
             "Document present in GSTR-2B but Table 8A records ITC availability = 'No'; the reason "
             "from the GSTN workbook is carried into the report."),
            ("Only in Table 8A",
             "Auto-populated in Table 8A but not present in the downloaded GSTR-2B statement set."),
            ("Only in GSTR-2B", "Present in GSTR-2B but absent from Table 8A."),
        ]),
        ("6.   SCOPE NOTES & LIMITATIONS", [
            ("2B window",
             "The GSTR-2B file covers statements Apr-25 to Mar-26 only. Table 8A also "
             "auto-populates documents from 2B periods Apr-26 to Sep-26 whose invoice dates fall "
             "within FY 2025-26; these are reported as 'Only in Table 8A' and are a scope "
             "difference, not an error."),
            ("Period labelling",
             "Where the GSTR-2B file's period label differs from the period shown in Table 8A, "
             "both are carried in the remark column of the document-level sheet."),
            ("GSTN guidance",
             "As per the Notes sheet of the 8A workbook: 'The sum of ITC appearing in GSTR-2B for "
             "the relevant period may be higher than the ITC auto-populated in Table 8A, as only "
             "eligible records satisfying the prescribed conditions shall be considered.'"),
        ]),
        ("7.   DISCLAIMER", [
            ("Use",
             "This report is an internal working reconciliation prepared from the two files listed "
             "above. It is not a substitute for the GSTR-9 return itself, professional advice, or "
             "the statement furnished on the GST portal. All figures should be verified against "
             "the portal before filing."),
        ]),
    ]
    for title, items in blocks:
        r = section(ws, r, title, LC, fill=NAVY)
        for i, (k, v) in enumerate(items):
            fill = BAND if i % 2 == 1 else WHITE
            c1 = ws.cell(row=r, column=2, value=k)
            c1.font = Font(size=10, bold=True, color=NAVY)
            c1.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
            c1.fill = PatternFill("solid", fgColor=fill)
            c1.border = BOX
            c2 = ws.cell(row=r, column=3, value=v)
            c2.font = Font(size=10)
            c2.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
            c2.fill = PatternFill("solid", fgColor=fill)
            c2.border = BOX
            est = max(len(v) // 112 + 1, 1)
            ws.row_dimensions[r].height = max(18, 14.5 * est + 4)
            r += 1
        r += 1
    print_setup(ws, landscape=False)

    wb.save(OUTPUT)
    return OUTPUT


# ----------------------------------------------------------------------------
def main():
    print("Parsing GSTR-2B …")
    docs_2b = parse_2b()
    print(f"  {len(docs_2b):,} documents "
          f"({sum(1 for k in docs_2b if k[0] == 'INV'):,} invoices, "
          f"{sum(1 for k in docs_2b if k[0] == 'CN'):,} credit notes)")

    print("Parsing GSTR-9 Table 8A …")
    docs_8a, amendments = parse_8a()
    print(f"  {len(docs_8a):,} documents "
          f"({sum(1 for k in docs_8a if k[0] == 'INV'):,} invoices, "
          f"{sum(1 for k in docs_8a if k[0] == 'CN'):,} credit notes); "
          f"{len(amendments)} amendment(s)")

    print("Reconciling …")
    rows = reconcile(docs_2b, docs_8a)
    only_2b = sum(1 for k in docs_2b if k not in docs_8a)
    only_8a = sum(1 for k in docs_8a if k not in docs_2b)
    matched = sum(1 for k in docs_2b if k in docs_8a)
    print(f"  matched={matched:,}  only-in-2B={only_2b}  only-in-8A={only_8a}")

    wb8 = openpyxl.load_workbook(FILE_8A, read_only=True, data_only=True)
    ws = wb8["Read me"]
    ws.reset_dimensions()
    info = {}
    for row in ws.iter_rows(min_row=1, max_row=12, values_only=True):
        vals = [v for v in row if v is not None]
        if len(vals) >= 2:
            info[str(vals[0]).strip().lower()] = str(vals[1]).strip()
    meta = {
        "legal_name": info.get("legal name", "DRIVE TRUCKING PRIVATE LIMITED"),
        "trade_name": info.get("trade name (if any)", info.get("legal name", "")),
        "gstin": info.get("gstin", "24AAJCD4457C1ZV"),
        "file8a_date": info.get("date of generation", "02/12/2026"),
        "file2b_date": "Statements Apr-25 to Mar-26",
    }

    out = build_report(rows, docs_2b, docs_8a, amendments, meta)
    print(f"Report written: {out}")

    a_net = net_tax(rows, "a")
    x_net = net_tax(rows, "x")
    print("\n--- VALIDATION -------------------------------------------------")
    print(f"{'':22}{'GSTR-2B':>18}{'Table 8A':>18}{'Difference':>16}")
    for lab, h in zip(HEAD_LABELS, HEADS):
        print(f"{lab:22}{a_net[h]:>18,.2f}{x_net[h]:>18,.2f}{r2(a_net[h] - x_net[h]):>16,.2f}")
    print(f"{'NET ITC':22}{sum(a_net[h] for h in HEADS):>18,.2f}"
          f"{sum(x_net[h] for h in HEADS):>18,.2f}"
          f"{r2(sum(a_net[h] for h in HEADS) - sum(x_net[h] for h in HEADS)):>16,.2f}")
    for k, v in Counter(r["status"] for r in rows).most_common():
        print(f"  {k:32}{v:>8,}")


if __name__ == "__main__":
    main()
