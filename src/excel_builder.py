"""Build the multi-sheet Reconciliation Excel workbook with live formulas and Arial styling."""

from __future__ import annotations

import io
from datetime import datetime
from typing import Any

import openpyxl
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

from src.analytics import AnalyticsResult, WorkingFileRow
from src.matcher import MatchResult
from src.parsers import ParsedDataset
from src.ulid_decoder import IST

# Consistent Arial palette
FONT_TITLE = Font(name="Arial", size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Arial", size=10, italic=True, color="37474F")
FONT_SECTION = Font(name="Arial", size=11, bold=True, color="1A237E")
FONT_HEADER = Font(name="Arial", size=10, bold=True, color="FFFFFF")
FONT_DATA = Font(name="Arial", size=10, bold=False, color="111827")
FONT_BOLD = Font(name="Arial", size=10, bold=True, color="111827")
FONT_TOTAL = Font(name="Arial", size=10, bold=True, color="0D47A1")
FONT_OK = Font(name="Arial", size=10, bold=True, color="1B5E20")
FONT_CHECK = Font(name="Arial", size=10, bold=True, color="B71C1C")
FONT_WARN = Font(name="Arial", size=10, bold=True, color="7C4D00")

FILL_TITLE = PatternFill("solid", fgColor="1E3A8A")
FILL_SECTION = PatternFill("solid", fgColor="E8EAF6")
FILL_HEADER = PatternFill("solid", fgColor="283593")
FILL_ZEBRA = PatternFill("solid", fgColor="F8FAFC")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_TOTAL = PatternFill("solid", fgColor="E3F2FD")
FILL_YELLOW = PatternFill("solid", fgColor="FFF59D")
FILL_MRP_INPUT = PatternFill("solid", fgColor="FFFDE7")
FILL_OK = PatternFill("solid", fgColor="C8E6C9")
FILL_CHECK = PatternFill("solid", fgColor="FFCDD2")
FILL_WARN = PatternFill("solid", fgColor="FFE082")

THIN_SIDE = Side(style="thin", color="CBD5E1")
MED_BOTTOM = Side(style="medium", color="1E3A8A")
BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=MED_BOTTOM)

FMT_RS = "#,##0.00"
FMT_INT = "#,##0"
FMT_PCT = "0.0%"
FMT_SIGNED_INT = "+#,##0;-#,##0;0"


def _set_cell(
    ws,
    row: int,
    col: int,
    value: Any = None,
    *,
    font: Font = FONT_DATA,
    fill: PatternFill | None = None,
    border: Border = BORDER_CELL,
    align: str = "left",
    num_format: str | None = None,
):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=(align == "left"))
    if num_format:
        cell.number_format = num_format
    return cell


def _style_header_row(ws, headers: list[str], row: int = 1) -> None:
    ws.row_dimensions[row].height = 26
    for idx, title in enumerate(headers, start=1):
        _set_cell(
            ws,
            row,
            idx,
            title,
            font=FONT_HEADER,
            fill=FILL_HEADER,
            border=BORDER_CELL,
            align="center",
        )
    ws.freeze_panes = f"A{row + 1}"


def _auto_fit_columns(ws, min_width: int = 10, max_width: int = 44) -> None:
    for col_cells in ws.columns:
        col_idx = col_cells[0].column
        max_len = 0
        for cell in col_cells:
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                # Approximate displayed width for formula columns
                s = "12,345.00"
            for line in s.splitlines():
                if len(line) > max_len:
                    max_len = len(line)
        width = max(min_width, min(max_width, max_len + 4))
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _data_end(n_rows: int, start_row: int = 2) -> int:
    """Return last data row index; keeps range valid (>= start_row) even when empty."""
    return start_row + n_rows - 1 if n_rows > 0 else start_row


def _total_row(n_rows: int, start_row: int = 2) -> int:
    return (start_row + n_rows) if n_rows > 0 else (start_row + 1)


def _add_ok_check_cf(ws, cell_ref: str) -> None:
    ws.conditional_formatting.add(
        cell_ref,
        CellIsRule(operator="equal", formula=['"OK"'], fill=FILL_OK, font=FONT_OK),
    )
    ws.conditional_formatting.add(
        cell_ref,
        CellIsRule(operator="equal", formula=['"CHECK"'], fill=FILL_CHECK, font=FONT_CHECK),
    )


def _write_working_file_sheet(
    wb: openpyxl.Workbook,
    working_rows: list[WorkingFileRow],
) -> tuple[int, int]:
    ws = wb.create_sheet("Working File")
    headers = [
        "order_status",
        "order_date",
        "order_id",
        "customer_name",
        "product_name",
        "Brand / Category",
        "quantity",
        "variant",
        "gst_percentage",
        "gst_amount",
        "net_amount",
        "total_amount (POS)",
        "ACTUAL CHARGED PER PRODUCT",
        "ACTUAL ORDER TOTAL",
        "AMOUNT RECEIVED",
        "DIFFERENCE",
        "BILLING MISMATCH",
        "Payment Mode / Status",
        "PhonePe UTR / Mode",
        "Time (IST)",
        "EGV Voucher (Rs)",
    ]
    _style_header_row(ws, headers)

    n = len(working_rows)
    for idx, row in enumerate(working_rows, start=1):
        r = idx + 1
        if "Missed" in row.payment_status:
            fill = FILL_YELLOW
        elif "POS-only" in row.payment_status:
            fill = FILL_MRP_INPUT
        elif "Review" in row.payment_status:
            fill = FILL_WARN
        elif "Marked" in row.payment_status or "Extra" in row.payment_status:
            fill = FILL_OK
        else:
            fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA

        _set_cell(ws, r, 1, row.order_status, fill=fill, align="center")
        _set_cell(ws, r, 2, row.order_date, fill=fill, align="center")
        _set_cell(ws, r, 3, row.order_id, font=(FONT_BOLD if row.order_id == "MISSED IN POS" else FONT_DATA), fill=fill)
        _set_cell(ws, r, 4, row.customer_name, fill=fill)
        _set_cell(ws, r, 5, row.product_name, fill=fill)
        _set_cell(ws, r, 6, row.category, font=FONT_BOLD, fill=fill)
        _set_cell(ws, r, 7, row.quantity, fill=fill, align="right", num_format=FMT_INT)
        _set_cell(ws, r, 8, row.variant, fill=fill, align="center")
        _set_cell(ws, r, 9, row.gst_percentage / 100.0 if row.gst_percentage else 0.0, fill=fill, align="right", num_format=FMT_PCT)
        _set_cell(ws, r, 10, row.gst_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 11, row.net_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 12, row.pos_order_total, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 13, row.actual_charged_per_product, fill=fill, align="right", num_format=FMT_RS)

        if row.is_first_order_row:
            end_grp = r + max(1, row.order_item_count) - 1
            _set_cell(ws, r, 14, f"=SUM(M{r}:M{end_grp})", font=FONT_BOLD, fill=fill, align="right", num_format=FMT_RS)
            _set_cell(ws, r, 15, row.amount_received, font=FONT_BOLD, fill=fill, align="right", num_format=FMT_RS)
            _set_cell(ws, r, 16, f'=IF(ISNUMBER(N{r}),N{r}-IF(ISNUMBER(O{r}),O{r},0),"")', fill=fill, align="right", num_format=FMT_RS)
            _set_cell(ws, r, 17, f'=IF(OR(C{r}="MISSED IN POS",C{r}="MANUAL ENTRY"),0,L{r}-N{r})', fill=fill, align="right", num_format=FMT_RS)
        else:
            for col_i in (14, 15, 16, 17):
                _set_cell(ws, r, col_i, None, fill=fill)

        _set_cell(ws, r, 18, row.payment_status, font=FONT_BOLD, fill=fill)
        _set_cell(ws, r, 19, row.utr, fill=fill)
        _set_cell(ws, r, 20, row.time_ist, fill=fill, align="center")
        _set_cell(ws, r, 21, row.egv_amount, fill=fill, align="right", num_format=FMT_RS)

    end_r = _data_end(n)
    tot_r = _total_row(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 3, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 7, f"=SUM(G2:G{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_INT)
    for col, let in [
        (10, "J"), (11, "K"), (12, "L"), (13, "M"),
        (14, "N"), (15, "O"), (16, "P"), (17, "Q"), (21, "U"),
    ]:
        _set_cell(ws, tot_r, col, f"=SUM({let}2:{let}{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)

    _auto_fit_columns(ws)
    return n, tot_r


def _write_matched_sheet(wb: openpyxl.Workbook, match_result: MatchResult) -> int:
    ws = wb.create_sheet("Matched")
    headers = [
        "#",
        "PhonePe Date & Time",
        "PhonePe UTR",
        "Terminal",
        "PhonePe Total (Rs)",
        "UPI Paid (Rs)",
        "EGV Voucher (Rs)",
        "POS Order ID",
        "POS Time (IST)",
        "Customer Name",
        "POS Status",
        "POS Total (Rs)",
        "GST / Amt Gap (Rs)",
        "Time Gap (sec)",
        "Match Type",
        "Confidence",
        "Reason / Notes",
    ]
    _style_header_row(ws, headers)

    n = len(match_result.matched)
    for idx, m in enumerate(match_result.matched, start=1):
        r = idx + 1
        fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA
        mtype_fill = FILL_OK if m.match_type == "Exact" else FILL_WARN
        mtype_font = FONT_OK if m.match_type == "Exact" else FONT_WARN
        _set_cell(ws, r, 1, idx, fill=fill, align="center", num_format=FMT_INT)
        _set_cell(ws, r, 2, m.phonepe.txn_dt.strftime("%Y-%m-%d %H:%M:%S"), fill=fill, align="center")
        _set_cell(ws, r, 3, m.phonepe.utr, fill=fill)
        _set_cell(ws, r, 4, m.phonepe.terminal_name, fill=fill)
        _set_cell(ws, r, 5, m.phonepe.amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 6, m.phonepe.upi_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 7, m.phonepe.egv_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 8, m.pos.order_id, fill=fill)
        _set_cell(ws, r, 9, m.pos.order_dt.strftime("%Y-%m-%d %H:%M:%S"), fill=fill, align="center")
        _set_cell(ws, r, 10, m.pos.customer_name, fill=fill)
        _set_cell(ws, r, 11, m.pos.order_status, fill=fill, align="center")
        _set_cell(ws, r, 12, m.pos.total_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 13, f"=L{r}-E{r}", fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 14, m.time_diff_sec, fill=fill, align="right", num_format=FMT_SIGNED_INT)
        _set_cell(ws, r, 15, m.match_type, font=mtype_font, fill=mtype_fill, align="center")
        _set_cell(ws, r, 16, m.confidence, fill=fill, align="center")
        _set_cell(ws, r, 17, m.reason, fill=fill)

    end_r = _data_end(n)
    tot_r = _total_row(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 2, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 3, f"=COUNTA(C2:C{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="center", num_format=FMT_INT)
    for col, let in [(5, "E"), (6, "F"), (7, "G"), (12, "L"), (13, "M")]:
        _set_cell(ws, tot_r, col, f"=SUM({let}2:{let}{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)

    _auto_fit_columns(ws)
    return n


def _write_phonepe_only_sheet(
    wb: openpyxl.Workbook,
    match_result: MatchResult,
    phonepe_tags: dict[str, list[dict[str, Any]]],
    cfg: dict[str, Any],
) -> int:
    from src.analytics import classify_product

    ws = wb.create_sheet("PhonePe-only")
    headers = [
        "#",
        "Date & Time",
        "PhonePe UTR",
        "PhonePe Ref ID",
        "Terminal",
        "PhonePe Total (Rs)",
        "UPI Paid (Rs)",
        "EGV Voucher (Rs)",
        "Product (Owner Fill)",
        "Qty (Owner Fill)",
        "Selling Price (Owner Fill)",
        "Category",
        "Action / Reason",
    ]
    _style_header_row(ws, headers)

    n = len(match_result.phonepe_only)
    if n == 0:
        for col in [9, 10, 11]:
            _set_cell(ws, 2, col, None, fill=FILL_YELLOW)
    else:
        for idx, pp in enumerate(match_result.phonepe_only, start=1):
            r = idx + 1
            fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA
            tags = phonepe_tags.get(pp.txn_key) or phonepe_tags.get(pp.phonepe_ref_id) or []
            if tags:
                prod_str = "; ".join(str(t.get("product_name", "")) for t in tags)
                qty_val: Any = sum(float(t.get("qty") or 1) for t in tags)
                sp_val: Any = round(sum(float(t.get("selling_price") or 0) * float(t.get("qty") or 1) for t in tags), 2)
                cats = []
                for t in tags:
                    c = str(t.get("category") or "").strip()
                    if not c:
                        c, _ = classify_product(str(t.get("product_name", "")), cfg)
                    if c not in cats:
                        cats.append(c)
                cat_str = ", ".join(cats)
                reason = "Product tag saved by owner (included in Category & MRP totals)"
            else:
                prod_str = None
                qty_val = None
                sp_val = None
                cat_str = None
                reason = "Missing in POS — fill Product, Qty, and Selling Price in yellow cells"

            _set_cell(ws, r, 1, idx, fill=fill, align="center", num_format=FMT_INT)
            _set_cell(ws, r, 2, pp.txn_dt.strftime("%Y-%m-%d %H:%M:%S"), fill=fill, align="center")
            _set_cell(ws, r, 3, pp.utr, fill=fill)
            _set_cell(ws, r, 4, pp.phonepe_ref_id, fill=fill)
            _set_cell(ws, r, 5, pp.terminal_name, fill=fill)
            _set_cell(ws, r, 6, pp.amount, fill=fill, align="right", num_format=FMT_RS)
            _set_cell(ws, r, 7, pp.upi_amount, fill=fill, align="right", num_format=FMT_RS)
            _set_cell(ws, r, 8, pp.egv_amount, fill=fill, align="right", num_format=FMT_RS)
            # Yellow editable cells for Product, Qty, Selling Price
            _set_cell(ws, r, 9, prod_str, font=FONT_BOLD, fill=FILL_YELLOW)
            _set_cell(ws, r, 10, qty_val, font=FONT_BOLD, fill=FILL_YELLOW, align="right", num_format=FMT_INT)
            _set_cell(ws, r, 11, sp_val, font=FONT_BOLD, fill=FILL_YELLOW, align="right", num_format=FMT_RS)
            _set_cell(ws, r, 12, cat_str, fill=fill)
            _set_cell(ws, r, 13, reason, fill=fill)

    end_r = _data_end(n)
    tot_r = _total_row(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 2, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 3, f"=COUNTA(C2:C{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="center", num_format=FMT_INT)
    for col, let in [(6, "F"), (7, "G"), (8, "H"), (11, "K")]:
        _set_cell(ws, tot_r, col, f"=SUM({let}2:{let}{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)

    _auto_fit_columns(ws)
    return n


def _write_pos_only_sheet(wb: openpyxl.Workbook, match_result: MatchResult) -> int:
    ws = wb.create_sheet("POS-only")
    headers = [
        "#",
        "Order ID",
        "Order Date",
        "Order Time (IST)",
        "Customer Name",
        "Order Status",
        "Order Type",
        "POS Total (Rs)",
        "Items Summary",
        "Owner Note (Cash / Card Check)",
    ]
    _style_header_row(ws, headers)

    n = len(match_result.pos_only)
    for idx, o in enumerate(match_result.pos_only, start=1):
        r = idx + 1
        fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA
        items_str = "; ".join(f"{it.product_name} (x{it.quantity:g})" for it in o.items)
        _set_cell(ws, r, 1, idx, fill=fill, align="center", num_format=FMT_INT)
        _set_cell(ws, r, 2, o.order_id, fill=fill)
        _set_cell(ws, r, 3, o.order_date, fill=fill, align="center")
        _set_cell(ws, r, 4, o.order_dt.strftime("%Y-%m-%d %H:%M:%S"), fill=fill, align="center")
        _set_cell(ws, r, 5, o.customer_name, fill=fill)
        _set_cell(ws, r, 6, o.order_status, fill=fill, align="center")
        _set_cell(ws, r, 7, o.order_type, fill=fill, align="center")
        _set_cell(ws, r, 8, o.total_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 9, items_str, fill=fill)
        _set_cell(ws, r, 10, "Not found in PhonePe — check if Cash / Card / Pending", fill=fill)

    end_r = _data_end(n)
    tot_r = _total_row(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 2, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 3, f"=COUNTA(B2:B{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="center", num_format=FMT_INT)
    _set_cell(ws, tot_r, 8, f"=SUM(H2:H{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)

    _auto_fit_columns(ws)
    return n


def _write_needs_review_sheet(wb: openpyxl.Workbook, match_result: MatchResult) -> int:
    ws = wb.create_sheet("Needs Review")
    headers = [
        "#",
        "PhonePe Date & Time",
        "PhonePe UTR",
        "PhonePe Total (Rs)",
        "UPI Paid (Rs)",
        "EGV Voucher (Rs)",
        "POS Order ID",
        "POS Time (IST)",
        "Customer Name",
        "POS Total (Rs)",
        "Amount Diff (POS - PP)",
        "Time Gap (sec)",
        "Reason / Action Needed",
    ]
    _style_header_row(ws, headers)

    n = len(match_result.needs_review)
    for idx, nr in enumerate(match_result.needs_review, start=1):
        r = idx + 1
        fill = FILL_WARN
        _set_cell(ws, r, 1, idx, fill=fill, align="center", num_format=FMT_INT)
        _set_cell(ws, r, 2, nr.phonepe.txn_dt.strftime("%Y-%m-%d %H:%M:%S"), fill=fill, align="center")
        _set_cell(ws, r, 3, nr.phonepe.utr, fill=fill)
        _set_cell(ws, r, 4, nr.phonepe.amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 5, nr.phonepe.upi_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 6, nr.phonepe.egv_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 7, nr.pos.order_id, fill=fill)
        _set_cell(ws, r, 8, nr.pos.order_dt.strftime("%Y-%m-%d %H:%M:%S"), fill=fill, align="center")
        _set_cell(ws, r, 9, nr.pos.customer_name, fill=fill)
        _set_cell(ws, r, 10, nr.pos.total_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 11, f"=J{r}-D{r}", font=FONT_BOLD, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 12, nr.time_diff_sec, fill=fill, align="right", num_format=FMT_SIGNED_INT)
        _set_cell(ws, r, 13, nr.reason, fill=fill)

    end_r = _data_end(n)
    tot_r = _total_row(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 2, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 3, f"=COUNTA(C2:C{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="center", num_format=FMT_INT)
    for col, let in [(4, "D"), (5, "E"), (6, "F"), (10, "J"), (11, "K")]:
        _set_cell(ws, tot_r, col, f"=SUM({let}2:{let}{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)

    _auto_fit_columns(ws)
    return n


def _write_pos_items_sheet(wb: openpyxl.Workbook, analytics: AnalyticsResult) -> int:
    ws = wb.create_sheet("POS Items")
    headers = [
        "#",
        "Source",
        "Order ID",
        "Order Date",
        "Customer Name",
        "PhonePe UTR",
        "Product Name",
        "Variant",
        "Category",
        "Category Status",
        "Qty",
        "POS Net (Rs)",
        "POS GST (Rs)",
        "POS Value (Net+GST)",
        "Actual Sale (Rs)",
        "Unit MRP (Rs)",
        "MRP Total (Rs)",
        "Discount (Rs)",
        "Discount %",
        "Match Type",
    ]
    _style_header_row(ws, headers)

    n = len(analytics.item_rows)
    for idx, it in enumerate(analytics.item_rows, start=1):
        r = idx + 1
        fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA
        cat_status = "New - Needs Category" if it.is_unknown_category else "Known"
        cat_status_fill = FILL_WARN if it.is_unknown_category else fill
        variant_val = it.variant.strip() if it.variant and it.variant.strip() else "-"

        _set_cell(ws, r, 1, idx, fill=fill, align="center", num_format=FMT_INT)
        _set_cell(ws, r, 2, it.source, fill=fill, align="center")
        _set_cell(ws, r, 3, it.order_id, fill=fill)
        _set_cell(ws, r, 4, it.order_date, fill=fill, align="center")
        _set_cell(ws, r, 5, it.customer_name, fill=fill)
        _set_cell(ws, r, 6, it.utr, fill=fill)
        _set_cell(ws, r, 7, it.product_name, fill=fill)
        _set_cell(ws, r, 8, variant_val, fill=fill, align="center")
        _set_cell(ws, r, 9, it.category, font=FONT_BOLD, fill=fill)
        _set_cell(ws, r, 10, cat_status, fill=cat_status_fill, align="center")
        _set_cell(ws, r, 11, it.quantity, fill=fill, align="right", num_format=FMT_INT)
        _set_cell(ws, r, 12, it.pos_net_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 13, it.pos_gst_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 14, f"=L{r}+M{r}", fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 15, it.actual_sale, font=FONT_BOLD, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(
            ws,
            r,
            16,
            it.mrp_unit,
            fill=(FILL_MRP_INPUT if it.mrp_unit is None else fill),
            align="right",
            num_format=FMT_RS,
        )
        _set_cell(ws, r, 17, f'=IF(ISNUMBER(P{r}),P{r}*K{r},"")', fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 18, f'=IF(ISNUMBER(Q{r}),Q{r}-O{r},"")', fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 19, f'=IF(AND(ISNUMBER(Q{r}),Q{r}>0),R{r}/Q{r},"")', fill=fill, align="right", num_format=FMT_PCT)
        _set_cell(ws, r, 20, it.match_type, fill=fill, align="center")

    end_r = _data_end(n)
    tot_r = _total_row(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 3, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 11, f"=SUM(K2:K{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_INT)
    for col, let in [(12, "L"), (13, "M"), (14, "N"), (15, "O"), (17, "Q"), (18, "R")]:
        _set_cell(ws, tot_r, col, f"=SUM({let}2:{let}{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)
    _set_cell(ws, tot_r, 19, f"=IF(Q{tot_r}>0,R{tot_r}/Q{tot_r},0)", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_PCT)

    _auto_fit_columns(ws)
    return n


def _write_category_sales_sheet(
    wb: openpyxl.Workbook,
    analytics: AnalyticsResult,
    cfg: dict[str, Any],
    items_n: int,
) -> tuple[int, int]:
    ws = wb.create_sheet("Category Sales")
    headers = [
        "Category",
        "Bill Rows",
        "Total Qty (Pieces)",
        "POS Value (Rs)",
        "Actual Sale (Rs)",
        "Share %",
        "MRP Total (Priced Items)",
        "Discount (Rs)",
        "Discount %",
        "Items Missing MRP",
    ]
    _style_header_row(ws, headers)

    categories: list[str] = []
    for r in cfg.get("category_rules", []):
        c = r.get("category", "")
        if c and c not in categories:
            categories.append(c)
    default_cat = cfg.get("default_category", "Other (Laddu/Chakli)")
    if default_cat not in categories:
        categories.append(default_cat)
    for c_row in analytics.category_summary:
        if c_row.category not in categories:
            categories.append(c_row.category)

    items_end = _data_end(items_n)
    n = len(categories)
    tot_r = _total_row(n)

    for idx, cat in enumerate(categories, start=1):
        r = idx + 1
        fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA
        _set_cell(ws, r, 1, cat, font=FONT_BOLD, fill=fill)
        _set_cell(ws, r, 2, f"=COUNTIF('POS Items'!$I$2:$I${items_end},A{r})", fill=fill, align="right", num_format=FMT_INT)
        _set_cell(ws, r, 3, f"=SUMIF('POS Items'!$I$2:$I${items_end},A{r},'POS Items'!$K$2:$K${items_end})", fill=fill, align="right", num_format=FMT_INT)
        _set_cell(ws, r, 4, f"=SUMIF('POS Items'!$I$2:$I${items_end},A{r},'POS Items'!$N$2:$N${items_end})", fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 5, f"=SUMIF('POS Items'!$I$2:$I${items_end},A{r},'POS Items'!$O$2:$O${items_end})", font=FONT_BOLD, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 6, f"=IF($E${tot_r}>0,E{r}/$E${tot_r},0)", fill=fill, align="right", num_format=FMT_PCT)
        _set_cell(ws, r, 7, f"=SUMIF('POS Items'!$I$2:$I${items_end},A{r},'POS Items'!$Q$2:$Q${items_end})", fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 8, f"=SUMIF('POS Items'!$I$2:$I${items_end},A{r},'POS Items'!$R$2:$R${items_end})", fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 9, f"=IF(G{r}>0,H{r}/G{r},0)", fill=fill, align="right", num_format=FMT_PCT)
        # Count rows in category where Unit MRP (col P) is not a positive number
        _set_cell(
            ws,
            r,
            10,
            f"=B{r}-COUNTIFS('POS Items'!$I$2:$I${items_end},A{r},'POS Items'!$P$2:$P${items_end},\">0\")",
            fill=fill,
            align="right",
            num_format=FMT_INT,
        )

    end_r = _data_end(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 1, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col, let, fmt in [
        (2, "B", FMT_INT),
        (3, "C", FMT_INT),
        (4, "D", FMT_RS),
        (5, "E", FMT_RS),
        (6, "F", FMT_PCT),
        (7, "G", FMT_RS),
        (8, "H", FMT_RS),
        (10, "J", FMT_INT),
    ]:
        _set_cell(ws, tot_r, col, f"=SUM({let}2:{let}{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=fmt)
    _set_cell(ws, tot_r, 9, f"=IF(G{tot_r}>0,H{tot_r}/G{tot_r},0)", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_PCT)

    note_r = tot_r + 1
    _set_cell(
        ws,
        note_r,
        1,
        "Note: 'Bill Rows' = number of bill lines; 'Total Qty (Pieces)' = total units sold (e.g., 1 order with 2 Skylish packs = 1 Bill Row, 2 Qty).",
        font=FONT_SUBTITLE,
        border=None,
    )
    ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=6)

    if analytics.unknown_products:
        u_start = tot_r + 3
        _set_cell(ws, u_start, 1, "New / Unknown Products (Categorise in Settings):", font=FONT_WARN, fill=FILL_WARN)
        for offset, pname in enumerate(analytics.unknown_products, start=1):
            _set_cell(ws, u_start + offset, 1, pname, fill=FILL_MRP_INPUT)

    _auto_fit_columns(ws)
    return n, tot_r


def _write_actual_vs_mrp_sheet(
    wb: openpyxl.Workbook,
    analytics: AnalyticsResult,
    cfg: dict[str, Any],
    items_n: int,
) -> int:
    ws = wb.create_sheet("Actual vs MRP")
    headers = [
        "#",
        "Product Name",
        "Variant",
        "Category",
        "Qty Sold",
        "POS Value (Rs)",
        "Actual Sale (Rs)",
        "Unit MRP (Rs) [Editable]",
        "MRP Total (Rs)",
        "Discount (Rs)",
        "Discount %",
        "MRP Status",
    ]
    _style_header_row(ws, headers)

    # Deduplicate SKUs preserving category order then product name
    sku_map: dict[tuple[str, str, str], float | None] = {}
    for it in analytics.item_rows:
        variant_val = it.variant.strip() if it.variant and it.variant.strip() else "-"
        key = (it.product_name, variant_val, it.category)
        if key not in sku_map:
            sku_map[key] = it.mrp_unit

    skus = sorted(sku_map.keys(), key=lambda k: (k[2], k[0], k[1]))
    items_end = _data_end(items_n)
    n = len(skus)

    for idx, (pname, variant_val, cat) in enumerate(skus, start=1):
        r = idx + 1
        fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA
        mrp_unit = sku_map[(pname, variant_val, cat)]
        mrp_fill = FILL_MRP_INPUT if mrp_unit is None else fill

        _set_cell(ws, r, 1, idx, fill=fill, align="center", num_format=FMT_INT)
        _set_cell(ws, r, 2, pname, fill=fill)
        _set_cell(ws, r, 3, variant_val, fill=fill, align="center")
        _set_cell(ws, r, 4, cat, font=FONT_BOLD, fill=fill)
        _set_cell(
            ws,
            r,
            5,
            f"=SUMIFS('POS Items'!$K$2:$K${items_end},'POS Items'!$G$2:$G${items_end},B{r},'POS Items'!$H$2:$H${items_end},C{r},'POS Items'!$I$2:$I${items_end},D{r})",
            fill=fill,
            align="right",
            num_format=FMT_INT,
        )
        _set_cell(
            ws,
            r,
            6,
            f"=SUMIFS('POS Items'!$N$2:$N${items_end},'POS Items'!$G$2:$G${items_end},B{r},'POS Items'!$H$2:$H${items_end},C{r},'POS Items'!$I$2:$I${items_end},D{r})",
            fill=fill,
            align="right",
            num_format=FMT_RS,
        )
        _set_cell(
            ws,
            r,
            7,
            f"=SUMIFS('POS Items'!$O$2:$O${items_end},'POS Items'!$G$2:$G${items_end},B{r},'POS Items'!$H$2:$H${items_end},C{r},'POS Items'!$I$2:$I${items_end},D{r})",
            font=FONT_BOLD,
            fill=fill,
            align="right",
            num_format=FMT_RS,
        )
        _set_cell(ws, r, 8, mrp_unit, font=FONT_BOLD, fill=mrp_fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 9, f'=IF(ISNUMBER(H{r}),H{r}*E{r},"")', fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 10, f'=IF(ISNUMBER(I{r}),I{r}-G{r},"")', fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 11, f'=IF(AND(ISNUMBER(I{r}),I{r}>0),J{r}/I{r},"")', fill=fill, align="right", num_format=FMT_PCT)
        _set_cell(ws, r, 12, f'=IF(ISNUMBER(H{r}),"MRP Set","Enter Unit MRP")', fill=mrp_fill, align="center")

    end_r = _data_end(n)
    tot_r = _total_row(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 2, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 5, f"=SUM(E2:E{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_INT)
    for col, let in [(6, "F"), (7, "G"), (9, "I"), (10, "J")]:
        _set_cell(ws, tot_r, col, f"=SUM({let}2:{let}{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)
    _set_cell(ws, tot_r, 11, f"=IF(I{tot_r}>0,J{tot_r}/I{tot_r},0)", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_PCT)

    # Category-wise Discount Summary block below SKU table
    sec_r = tot_r + 2
    _set_cell(ws, sec_r, 1, "CATEGORY-WISE ACTUAL VS MRP SUMMARY", font=FONT_SECTION, fill=FILL_SECTION)
    ws.merge_cells(start_row=sec_r, start_column=1, end_row=sec_r, end_column=7)
    sub_headers = ["Category", "Qty Sold", "Actual Sale (Rs)", "MRP Total (Rs)", "Discount (Rs)", "Discount %"]
    hdr_r = sec_r + 1
    for c_i, h in enumerate(sub_headers, start=1):
        _set_cell(ws, hdr_r, c_i, h, font=FONT_HEADER, fill=FILL_HEADER, align="center")

    cats: list[str] = []
    for r_cfg in cfg.get("category_rules", []):
        c = r_cfg.get("category", "")
        if c and c not in cats:
            cats.append(c)
    default_cat = cfg.get("default_category", "Other (Laddu/Chakli)")
    if default_cat not in cats:
        cats.append(default_cat)
    for _, _, c in skus:
        if c not in cats:
            cats.append(c)

    c_start = hdr_r + 1
    for offset, cat in enumerate(cats):
        rr = c_start + offset
        fill = FILL_WHITE if offset % 2 == 0 else FILL_ZEBRA
        _set_cell(ws, rr, 1, cat, font=FONT_BOLD, fill=fill)
        _set_cell(ws, rr, 2, f"=SUMIF($D$2:$D${end_r},A{rr},$E$2:$E${end_r})", fill=fill, align="right", num_format=FMT_INT)
        _set_cell(ws, rr, 3, f"=SUMIF($D$2:$D${end_r},A{rr},$G$2:$G${end_r})", fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, rr, 4, f"=SUMIF($D$2:$D${end_r},A{rr},$I$2:$I${end_r})", fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, rr, 5, f"=SUMIF($D$2:$D${end_r},A{rr},$J$2:$J${end_r})", font=FONT_BOLD, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, rr, 6, f"=IF(D{rr}>0,E{rr}/D{rr},0)", fill=fill, align="right", num_format=FMT_PCT)

    c_end = c_start + len(cats) - 1
    c_tot = c_end + 1
    _set_cell(ws, c_tot, 1, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, c_tot, 2, f"=SUM(B{c_start}:B{c_end})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_INT)
    for col, let in [(3, "C"), (4, "D"), (5, "E")]:
        _set_cell(ws, c_tot, col, f"=SUM({let}{c_start}:{let}{c_end})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)
    _set_cell(ws, c_tot, 6, f"=IF(D{c_tot}>0,E{c_tot}/D{c_tot},0)", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_PCT)

    _auto_fit_columns(ws)
    return n


def _write_refunds_others_sheet(wb: openpyxl.Workbook, dataset: ParsedDataset) -> int:
    ws = wb.create_sheet("PhonePe Refunds & Others")
    headers = [
        "#",
        "Transaction Date",
        "Transaction Type",
        "Transaction Status",
        "PhonePe UTR",
        "PhonePe Ref ID",
        "Terminal Name",
        "Total Amount (Rs)",
        "UPI Amount (Rs)",
        "EGV Amount (Rs)",
        "Source File",
    ]
    _style_header_row(ws, headers)

    n = len(dataset.phonepe_other_txns)
    for idx, t in enumerate(dataset.phonepe_other_txns, start=1):
        r = idx + 1
        fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA
        _set_cell(ws, r, 1, idx, fill=fill, align="center", num_format=FMT_INT)
        _set_cell(ws, r, 2, t.txn_dt.strftime("%Y-%m-%d %H:%M:%S"), fill=fill, align="center")
        _set_cell(ws, r, 3, t.txn_type, fill=fill)
        _set_cell(ws, r, 4, t.txn_status, fill=fill, align="center")
        _set_cell(ws, r, 5, t.utr, fill=fill)
        _set_cell(ws, r, 6, t.phonepe_ref_id, fill=fill)
        _set_cell(ws, r, 7, t.terminal_name, fill=fill)
        _set_cell(ws, r, 8, t.amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 9, t.upi_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 10, t.egv_amount, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, r, 11, t.source_file, fill=fill)

    end_r = _data_end(n)
    tot_r = _total_row(n)
    for col in range(1, len(headers) + 1):
        _set_cell(ws, tot_r, col, None, font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 2, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, tot_r, 3, f"=COUNTA(E2:E{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="center", num_format=FMT_INT)
    for col, let in [(8, "H"), (9, "I"), (10, "J")]:
        _set_cell(ws, tot_r, col, f"=SUM({let}2:{let}{end_r})", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)

    _auto_fit_columns(ws)
    return n


def _to_numeric_if_amount(col_name: str, val: Any) -> Any:
    numeric_cols = {
        "total transaction amount", "upi amount", "wallet amount",
        "credit card amount", "debit card amount", "external wallet amount",
        "egv amount", "quantity", "gst_amount", "net_amount",
        "shipping_charge", "handling_charge", "total_amount",
    }
    if col_name.lower() in numeric_cols:
        if val is None or str(val).strip() == "":
            return 0.0
        try:
            return float(str(val).replace(",", "").strip())
        except ValueError:
            return val
    return val


def _write_raw_sheet(
    wb: openpyxl.Workbook,
    sheet_name: str,
    headers: list[str],
    rows: list[dict[str, Any]],
) -> dict[str, str]:
    ws = wb.create_sheet(sheet_name)
    _style_header_row(ws, headers)
    col_letters = {h.lower(): get_column_letter(i) for i, h in enumerate(headers, start=1)}

    for idx, rec in enumerate(rows, start=1):
        r = idx + 1
        fill = FILL_WHITE if idx % 2 == 1 else FILL_ZEBRA
        for c_i, h in enumerate(headers, start=1):
            v = _to_numeric_if_amount(h, rec.get(h, ""))
            is_num = isinstance(v, (int, float))
            _set_cell(
                ws,
                r,
                c_i,
                v,
                fill=fill,
                align=("right" if is_num else "left"),
                num_format=(FMT_RS if is_num and "amount" in h.lower() else None),
            )

    _auto_fit_columns(ws, min_width=10, max_width=36)
    return col_letters


def _write_summary_sheet(
    ws,
    *,
    dataset: ParsedDataset,
    match_result: MatchResult,
    analytics: AnalyticsResult,
    matched_n: int,
    pp_only_n: int,
    pos_only_n: int,
    review_n: int,
    refunds_n: int,
    cat_tot_row: int,
    wf_n: int,
    wf_tot_row: int,
    pp_raw_cols: dict[str, str],
    pp_raw_n: int,
    has_tagged_pp_only: bool,
) -> None:
    m_end = _data_end(matched_n)
    pp_end = _data_end(pp_only_n)
    po_end = _data_end(pos_only_n)
    nr_end = _data_end(review_n)
    ro_end = _data_end(refunds_n)
    rp_end = _data_end(pp_raw_n)

    c_type = pp_raw_cols.get("transaction type", "B")
    c_status = pp_raw_cols.get("transaction status", "I")
    c_tot = pp_raw_cols.get("total transaction amount", "G")
    c_upi = pp_raw_cols.get("upi amount", "J")
    c_egv = pp_raw_cols.get("egv amount", "O")

    dates_sorted = sorted(
        {t.txn_dt.strftime("%Y-%m-%d") for t in dataset.phonepe_txns}
        | {o.order_date for o in dataset.pos_orders if o.order_date}
    )

    # Title Banner
    ws.row_dimensions[1].height = 32
    _set_cell(ws, 1, 1, "SALES RECONCILIATION SUMMARY (PhonePe vs HeyHomie POS)", font=FONT_TITLE, fill=FILL_TITLE, align="left")
    ws.merge_cells("A1:E1")
    _set_cell(
        ws,
        2,
        1,
        f"Dates: {', '.join(dates_sorted) or 'N/A'}  |  Generated: {datetime.now(IST).strftime('%d %b %Y, %I:%M %p IST')}  |  "
        f"Abandoned Carts Ignored: {dataset.abandoned_cart_ids_ignored} orders ({dataset.abandoned_cart_rows_ignored} rows)",
        font=FONT_SUBTITLE,
        fill=FILL_ZEBRA,
    )
    ws.merge_cells("A2:E2")

    # Section A: Count Check
    r = 4
    _set_cell(ws, r, 1, "1. COUNT CHECK (PhonePe vs POS)", font=FONT_SECTION, fill=FILL_SECTION)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    r += 1
    for c_i, h in enumerate(["Metric", "PhonePe / Value", "POS / Target", "Difference", "Status"], start=1):
        _set_cell(ws, r, c_i, h, font=FONT_HEADER, fill=FILL_HEADER, align="center")

    r_pp_cnt = r + 1
    _set_cell(ws, r_pp_cnt, 1, "Valid Transactions / Orders Count", font=FONT_BOLD, fill=FILL_WHITE)
    _set_cell(
        ws,
        r_pp_cnt,
        2,
        f"=COUNTIFS('Raw PhonePe'!${c_type}$2:${c_type}${rp_end},\"FORWARD_TRANSACTION\",'Raw PhonePe'!${c_status}$2:${c_status}${rp_end},\"COMPLETED\")",
        font=FONT_BOLD,
        fill=FILL_WHITE,
        align="right",
        num_format=FMT_INT,
    )
    _set_cell(
        ws,
        r_pp_cnt,
        3,
        f"=COUNTA('Matched'!H2:H{m_end})+COUNTA('Needs Review'!G2:G{nr_end})+COUNTA('POS-only'!B2:B{po_end})",
        font=FONT_BOLD,
        fill=FILL_WHITE,
        align="right",
        num_format=FMT_INT,
    )
    _set_cell(ws, r_pp_cnt, 4, f"=B{r_pp_cnt}-C{r_pp_cnt}", font=FONT_BOLD, fill=FILL_WHITE, align="right", num_format=FMT_SIGNED_INT)
    cnt_ok = len(dataset.phonepe_txns) == len(dataset.pos_orders)
    _set_cell(
        ws,
        r_pp_cnt,
        5,
        f'=IF(B{r_pp_cnt}=C{r_pp_cnt},"OK","CHECK")',
        font=(FONT_OK if cnt_ok else FONT_CHECK),
        fill=(FILL_OK if cnt_ok else FILL_CHECK),
        align="center",
    )
    _add_ok_check_cf(ws, f"E{r_pp_cnt}")

    # Section B: Amount Check
    r_amt = r_pp_cnt + 2
    _set_cell(ws, r_amt, 1, "2. AMOUNT CHECK (Total Sales: PhonePe vs POS)", font=FONT_SECTION, fill=FILL_SECTION)
    ws.merge_cells(start_row=r_amt, start_column=1, end_row=r_amt, end_column=5)
    r_amt_hdr = r_amt + 1
    for c_i, h in enumerate(["Metric", "PhonePe (Rs)", "POS (Rs)", "Difference (Rs)", "Amount Status"], start=1):
        _set_cell(ws, r_amt_hdr, c_i, h, font=FONT_HEADER, fill=FILL_HEADER, align="center")

    r_amt_val = r_amt_hdr + 1
    _set_cell(ws, r_amt_val, 1, "Total Sales Amount (incl. EGV / incl. GST)", font=FONT_BOLD, fill=FILL_WHITE)
    _set_cell(
        ws,
        r_amt_val,
        2,
        f"=SUMIFS('Raw PhonePe'!${c_tot}$2:${c_tot}${rp_end},'Raw PhonePe'!${c_type}$2:${c_type}${rp_end},\"FORWARD_TRANSACTION\",'Raw PhonePe'!${c_status}$2:${c_status}${rp_end},\"COMPLETED\")",
        font=FONT_BOLD,
        fill=FILL_WHITE,
        align="right",
        num_format=FMT_RS,
    )
    _set_cell(
        ws,
        r_amt_val,
        3,
        f"=SUM('Matched'!L2:L{m_end})+SUM('Needs Review'!J2:J{nr_end})+SUM('POS-only'!H2:H{po_end})",
        font=FONT_BOLD,
        fill=FILL_WHITE,
        align="right",
        num_format=FMT_RS,
    )
    _set_cell(ws, r_amt_val, 4, f"=B{r_amt_val}-C{r_amt_val}", font=FONT_BOLD, fill=FILL_WHITE, align="right", num_format=FMT_RS)
    amt_diff = round(sum(t.amount for t in dataset.phonepe_txns) - sum(o.total_amount for o in dataset.pos_orders), 2)
    amt_status_fill = FILL_OK if abs(amt_diff) < 0.01 else FILL_WARN
    amt_status_font = FONT_OK if abs(amt_diff) < 0.01 else FONT_WARN
    _set_cell(
        ws,
        r_amt_val,
        5,
        f'=IF(ABS(D{r_amt_val})<0.01,"OK (Exact Match)",IF(D{r_amt_val}>0,"PhonePe Rs " & TEXT(ABS(D{r_amt_val}),"#,##0.00") & " higher","PhonePe Rs " & TEXT(ABS(D{r_amt_val}),"#,##0.00") & " lower"))',
        font=amt_status_font,
        fill=amt_status_fill,
        align="center",
    )

    # Bank vs Gift Voucher split
    r_vouch = r_amt_val + 1
    _set_cell(ws, r_vouch, 1, "PhonePe UPI (Settles to Bank Account)", fill=FILL_ZEBRA)
    _set_cell(
        ws,
        r_vouch,
        2,
        f"=SUMIFS('Raw PhonePe'!${c_upi}$2:${c_upi}${rp_end},'Raw PhonePe'!${c_type}$2:${c_type}${rp_end},\"FORWARD_TRANSACTION\",'Raw PhonePe'!${c_status}$2:${c_status}${rp_end},\"COMPLETED\")",
        fill=FILL_ZEBRA,
        align="right",
        num_format=FMT_RS,
    )
    _set_cell(ws, r_vouch, 3, "Bank Settlement", fill=FILL_ZEBRA, align="center")
    _set_cell(ws, r_vouch, 4, None, fill=FILL_ZEBRA)
    _set_cell(ws, r_vouch, 5, "Reaches bank account", fill=FILL_ZEBRA, align="center")

    r_egv = r_vouch + 1
    _set_cell(ws, r_egv, 1, "EGV Gift Voucher Amount (Separate — Does not reach bank)", font=FONT_BOLD, fill=FILL_WARN)
    _set_cell(
        ws,
        r_egv,
        2,
        f"=SUMIFS('Raw PhonePe'!${c_egv}$2:${c_egv}${rp_end},'Raw PhonePe'!${c_type}$2:${c_type}${rp_end},\"FORWARD_TRANSACTION\",'Raw PhonePe'!${c_status}$2:${c_status}${rp_end},\"COMPLETED\")",
        font=FONT_BOLD,
        fill=FILL_WARN,
        align="right",
        num_format=FMT_RS,
    )
    _set_cell(ws, r_egv, 3, "Voucher", font=FONT_BOLD, fill=FILL_WARN, align="center")
    _set_cell(ws, r_egv, 4, None, fill=FILL_WARN)
    _set_cell(ws, r_egv, 5, "Shown separately", font=FONT_WARN, fill=FILL_WARN, align="center")

    # Section C: Match Breakdown
    r_brk = r_egv + 2
    _set_cell(ws, r_brk, 1, "3. MATCHING BREAKDOWN (Global 1-to-1)", font=FONT_SECTION, fill=FILL_SECTION)
    ws.merge_cells(start_row=r_brk, start_column=1, end_row=r_brk, end_column=5)
    r_brk_hdr = r_brk + 1
    for c_i, h in enumerate(["Bucket / Type", "Count", "PhonePe Amount (Rs)", "POS Amount (Rs)", "Notes"], start=1):
        _set_cell(ws, r_brk_hdr, c_i, h, font=FONT_HEADER, fill=FILL_HEADER, align="center")

    r_m_tot = r_brk_hdr + 1
    _set_cell(ws, r_m_tot, 1, "Matched Total (Exact + GST-type)", font=FONT_BOLD, fill=FILL_OK)
    _set_cell(ws, r_m_tot, 2, f"=COUNTA('Matched'!C2:C{m_end})", font=FONT_BOLD, fill=FILL_OK, align="right", num_format=FMT_INT)
    _set_cell(ws, r_m_tot, 3, f"=SUM('Matched'!E2:E{m_end})", font=FONT_BOLD, fill=FILL_OK, align="right", num_format=FMT_RS)
    _set_cell(ws, r_m_tot, 4, f"=SUM('Matched'!L2:L{m_end})", font=FONT_BOLD, fill=FILL_OK, align="right", num_format=FMT_RS)
    _set_cell(ws, r_m_tot, 5, "See Matched sheet", fill=FILL_OK)

    r_exact = r_m_tot + 1
    _set_cell(ws, r_exact, 1, "   - Exact Match", fill=FILL_WHITE)
    _set_cell(ws, r_exact, 2, f'=COUNTIF(\'Matched\'!O2:O{m_end},"Exact")', fill=FILL_WHITE, align="right", num_format=FMT_INT)
    _set_cell(ws, r_exact, 3, f'=SUMIF(\'Matched\'!O2:O{m_end},"Exact",\'Matched\'!E2:E{m_end})', fill=FILL_WHITE, align="right", num_format=FMT_RS)
    _set_cell(ws, r_exact, 4, f'=SUMIF(\'Matched\'!O2:O{m_end},"Exact",\'Matched\'!L2:L{m_end})', fill=FILL_WHITE, align="right", num_format=FMT_RS)
    _set_cell(ws, r_exact, 5, "POS Total = PhonePe Amount", fill=FILL_WHITE)

    r_gst = r_exact + 1
    _set_cell(ws, r_gst, 1, "   - GST Not Collected Match", fill=FILL_ZEBRA)
    _set_cell(ws, r_gst, 2, f'=COUNTIF(\'Matched\'!O2:O{m_end},"GST not collected")', fill=FILL_ZEBRA, align="right", num_format=FMT_INT)
    _set_cell(ws, r_gst, 3, f'=SUMIF(\'Matched\'!O2:O{m_end},"GST not collected",\'Matched\'!E2:E{m_end})', fill=FILL_ZEBRA, align="right", num_format=FMT_RS)
    _set_cell(ws, r_gst, 4, f'=SUMIF(\'Matched\'!O2:O{m_end},"GST not collected",\'Matched\'!L2:L{m_end})', fill=FILL_ZEBRA, align="right", num_format=FMT_RS)
    _set_cell(ws, r_gst, 5, "POS added extra 5% GST", fill=FILL_ZEBRA)

    r_gst_gap = r_gst + 1
    _set_cell(ws, r_gst_gap, 1, "GST Gap Total (Matched POS - PhonePe)", font=FONT_BOLD, fill=FILL_WHITE)
    _set_cell(ws, r_gst_gap, 2, f"=B{r_gst}", fill=FILL_WHITE, align="right", num_format=FMT_INT)
    _set_cell(ws, r_gst_gap, 3, None, fill=FILL_WHITE)
    _set_cell(ws, r_gst_gap, 4, f"=SUM('Matched'!M2:M{m_end})", font=FONT_BOLD, fill=FILL_WHITE, align="right", num_format=FMT_RS)
    _set_cell(ws, r_gst_gap, 5, "GST not collected from customer", fill=FILL_WHITE)

    r_nr = r_gst_gap + 1
    _set_cell(ws, r_nr, 1, "Needs Review (Close in time, different amount)", font=FONT_BOLD, fill=FILL_WARN)
    _set_cell(ws, r_nr, 2, f"=COUNTA('Needs Review'!C2:C{nr_end})", font=FONT_BOLD, fill=FILL_WARN, align="right", num_format=FMT_INT)
    _set_cell(ws, r_nr, 3, f"=SUM('Needs Review'!D2:D{nr_end})", font=FONT_BOLD, fill=FILL_WARN, align="right", num_format=FMT_RS)
    _set_cell(ws, r_nr, 4, f"=SUM('Needs Review'!J2:J{nr_end})", font=FONT_BOLD, fill=FILL_WARN, align="right", num_format=FMT_RS)
    _set_cell(ws, r_nr, 5, "Check Needs Review sheet", fill=FILL_WARN)

    r_ppo = r_nr + 1
    _set_cell(ws, r_ppo, 1, "PhonePe-only (Missing in POS)", font=FONT_BOLD, fill=FILL_YELLOW)
    _set_cell(ws, r_ppo, 2, f"=COUNTA('PhonePe-only'!C2:C{pp_end})", font=FONT_BOLD, fill=FILL_YELLOW, align="right", num_format=FMT_INT)
    _set_cell(ws, r_ppo, 3, f"=SUM('PhonePe-only'!F2:F{pp_end})", font=FONT_BOLD, fill=FILL_YELLOW, align="right", num_format=FMT_RS)
    _set_cell(ws, r_ppo, 4, 0.0, fill=FILL_YELLOW, align="right", num_format=FMT_RS)
    _set_cell(ws, r_ppo, 5, "Tag products in yellow cells", fill=FILL_YELLOW)

    r_poso = r_ppo + 1
    _set_cell(ws, r_poso, 1, "POS-only (Possible Cash / Card)", font=FONT_BOLD, fill=FILL_ZEBRA)
    _set_cell(ws, r_poso, 2, f"=COUNTA('POS-only'!B2:B{po_end})", font=FONT_BOLD, fill=FILL_ZEBRA, align="right", num_format=FMT_INT)
    _set_cell(ws, r_poso, 3, 0.0, fill=FILL_ZEBRA, align="right", num_format=FMT_RS)
    _set_cell(ws, r_poso, 4, f"=SUM('POS-only'!H2:H{po_end})", font=FONT_BOLD, fill=FILL_ZEBRA, align="right", num_format=FMT_RS)
    _set_cell(ws, r_poso, 5, "Verify on POS-only sheet", fill=FILL_ZEBRA)

    r_ref = r_poso + 1
    _set_cell(ws, r_ref, 1, "PhonePe Refunds / Non-Completed (Separate sheet)", fill=FILL_WHITE)
    _set_cell(ws, r_ref, 2, f"=COUNTA('PhonePe Refunds & Others'!E2:E{ro_end})", fill=FILL_WHITE, align="right", num_format=FMT_INT)
    _set_cell(ws, r_ref, 3, f"=SUM('PhonePe Refunds & Others'!H2:H{ro_end})", fill=FILL_WHITE, align="right", num_format=FMT_RS)
    _set_cell(ws, r_ref, 4, None, fill=FILL_WHITE)
    _set_cell(ws, r_ref, 5, "Excluded from main sales totals", fill=FILL_WHITE)

    # Section D: Self-Checks
    r_sc = r_ref + 2
    _set_cell(ws, r_sc, 1, "4. SELF-CHECK AUDIT (Zero Leak Check)", font=FONT_SECTION, fill=FILL_SECTION)
    ws.merge_cells(start_row=r_sc, start_column=1, end_row=r_sc, end_column=5)
    r_sc_hdr = r_sc + 1
    for c_i, h in enumerate(["Check Rule", "Calculated", "Expected", "Difference", "Status"], start=1):
        _set_cell(ws, r_sc_hdr, c_i, h, font=FONT_HEADER, fill=FILL_HEADER, align="center")

    r_sc1 = r_sc_hdr + 1
    _set_cell(ws, r_sc1, 1, "Matched + Needs Review + PhonePe-only = PhonePe Count", font=FONT_BOLD, fill=FILL_WHITE)
    _set_cell(ws, r_sc1, 2, f"=B{r_m_tot}+B{r_nr}+B{r_ppo}", font=FONT_BOLD, fill=FILL_WHITE, align="right", num_format=FMT_INT)
    _set_cell(ws, r_sc1, 3, f"=B{r_pp_cnt}", font=FONT_BOLD, fill=FILL_WHITE, align="right", num_format=FMT_INT)
    _set_cell(ws, r_sc1, 4, f"=B{r_sc1}-C{r_sc1}", fill=FILL_WHITE, align="right", num_format=FMT_INT)
    _set_cell(ws, r_sc1, 5, f'=IF(B{r_sc1}=C{r_sc1},"OK","CHECK")', font=FONT_OK, fill=FILL_OK, align="center")
    _add_ok_check_cf(ws, f"E{r_sc1}")

    r_sc2 = r_sc1 + 1
    _set_cell(ws, r_sc2, 1, "Matched + Needs Review + PhonePe-only = PhonePe Amount", font=FONT_BOLD, fill=FILL_ZEBRA)
    _set_cell(ws, r_sc2, 2, f"=C{r_m_tot}+C{r_nr}+C{r_ppo}", font=FONT_BOLD, fill=FILL_ZEBRA, align="right", num_format=FMT_RS)
    _set_cell(ws, r_sc2, 3, f"=B{r_amt_val}", font=FONT_BOLD, fill=FILL_ZEBRA, align="right", num_format=FMT_RS)
    _set_cell(ws, r_sc2, 4, f"=B{r_sc2}-C{r_sc2}", fill=FILL_ZEBRA, align="right", num_format=FMT_RS)
    _set_cell(ws, r_sc2, 5, f'=IF(ABS(D{r_sc2})<0.01,"OK","CHECK")', font=FONT_OK, fill=FILL_OK, align="center")
    _add_ok_check_cf(ws, f"E{r_sc2}")

    r_sc3 = r_sc2 + 1
    cat_expected_formula = (
        f"=C{r_m_tot}+SUMIF('PhonePe-only'!I2:I{pp_end},\"<>\",'PhonePe-only'!F2:F{pp_end})"
        if has_tagged_pp_only
        else f"=C{r_m_tot}"
    )
    _set_cell(ws, r_sc3, 1, "Category Actual Sale Total = Reconciled PhonePe Total", font=FONT_BOLD, fill=FILL_WHITE)
    _set_cell(ws, r_sc3, 2, f"='Category Sales'!E{cat_tot_row}", font=FONT_BOLD, fill=FILL_WHITE, align="right", num_format=FMT_RS)
    _set_cell(ws, r_sc3, 3, cat_expected_formula, font=FONT_BOLD, fill=FILL_WHITE, align="right", num_format=FMT_RS)
    _set_cell(ws, r_sc3, 4, f"=B{r_sc3}-C{r_sc3}", fill=FILL_WHITE, align="right", num_format=FMT_RS)
    _set_cell(ws, r_sc3, 5, f'=IF(ABS(D{r_sc3})<0.01,"OK","CHECK")', font=FONT_OK, fill=FILL_OK, align="center")
    _add_ok_check_cf(ws, f"E{r_sc3}")

    # Section E: Category Snapshot linked to Category Sales
    r_cat = r_sc3 + 2
    _set_cell(ws, r_cat, 1, "5. CATEGORY SALES SNAPSHOT (Live Link)", font=FONT_SECTION, fill=FILL_SECTION)
    ws.merge_cells(start_row=r_cat, start_column=1, end_row=r_cat, end_column=5)
    r_cat_hdr = r_cat + 1
    for c_i, h in enumerate(["Category", "Qty", "Actual Sale (Rs)", "MRP Total (Priced)", "Discount (Rs)"], start=1):
        _set_cell(ws, r_cat_hdr, c_i, h, font=FONT_HEADER, fill=FILL_HEADER, align="center")

    num_cats = max(0, cat_tot_row - 2)
    for idx in range(num_cats):
        src_r = 2 + idx
        dst_r = r_cat_hdr + 1 + idx
        fill = FILL_WHITE if idx % 2 == 0 else FILL_ZEBRA
        _set_cell(ws, dst_r, 1, f"='Category Sales'!A{src_r}", font=FONT_BOLD, fill=fill)
        _set_cell(ws, dst_r, 2, f"='Category Sales'!C{src_r}", fill=fill, align="right", num_format=FMT_INT)
        _set_cell(ws, dst_r, 3, f"='Category Sales'!E{src_r}", font=FONT_BOLD, fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, dst_r, 4, f"='Category Sales'!G{src_r}", fill=fill, align="right", num_format=FMT_RS)
        _set_cell(ws, dst_r, 5, f"='Category Sales'!H{src_r}", fill=fill, align="right", num_format=FMT_RS)

    r_cat_sum_tot = r_cat_hdr + 1 + num_cats
    _set_cell(ws, r_cat_sum_tot, 1, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL)
    _set_cell(ws, r_cat_sum_tot, 2, f"='Category Sales'!C{cat_tot_row}", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_INT)
    _set_cell(ws, r_cat_sum_tot, 3, f"='Category Sales'!E{cat_tot_row}", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)
    _set_cell(ws, r_cat_sum_tot, 4, f"='Category Sales'!G{cat_tot_row}", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)
    _set_cell(ws, r_cat_sum_tot, 5, f"='Category Sales'!H{cat_tot_row}", font=FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right", num_format=FMT_RS)

    # Section F: Final Merged Payment Received (Working File summary)
    wf_end = _data_end(wf_n)
    r_fin = r_cat_sum_tot + 2
    _set_cell(ws, r_fin, 1, "6. FINAL MERGED PAYMENT SUMMARY (Working File Total)", font=FONT_SECTION, fill=FILL_SECTION)
    ws.merge_cells(start_row=r_fin, start_column=1, end_row=r_fin, end_column=5)
    r_fin_hdr = r_fin + 1
    for c_i, h in enumerate(["Payment Source", "Amount (Rs)", "Count / Notes", "", ""], start=1):
        _set_cell(ws, r_fin_hdr, c_i, h, font=FONT_HEADER, fill=FILL_HEADER, align="center")
    ws.merge_cells(start_row=r_fin_hdr, start_column=3, end_row=r_fin_hdr, end_column=5)

    r_f1 = r_fin_hdr + 1
    _set_cell(ws, r_f1, 1, "PhonePe Total Received (UPI + EGV)", font=FONT_BOLD, fill=FILL_WHITE)
    _set_cell(ws, r_f1, 2, f"=B{r_amt_val}", font=FONT_BOLD, fill=FILL_WHITE, align="right", num_format=FMT_RS)
    _set_cell(ws, r_f1, 3, "Matched + Needs Review + PhonePe-only", fill=FILL_WHITE)
    ws.merge_cells(start_row=r_f1, start_column=3, end_row=r_f1, end_column=5)

    r_f2 = r_f1 + 1
    _set_cell(ws, r_f2, 1, "POS-only Cash / Card + Manual Marked Received", fill=FILL_ZEBRA)
    _set_cell(
        ws,
        r_f2,
        2,
        f"=SUMIF('Working File'!R2:R{wf_end},\"*Marked*\",'Working File'!O2:O{wf_end})+SUMIF('Working File'!R2:R{wf_end},\"Extra*\",'Working File'!O2:O{wf_end})",
        fill=FILL_ZEBRA,
        align="right",
        num_format=FMT_RS,
    )
    _set_cell(ws, r_f2, 3, "Includes Cash/Card marked in the Tagging tab", fill=FILL_ZEBRA)
    ws.merge_cells(start_row=r_f2, start_column=3, end_row=r_f2, end_column=5)

    r_f3 = r_f2 + 1
    _set_cell(ws, r_f3, 1, "FINAL TOTAL PAYMENT RECEIVED (Working File Col O)", font=FONT_TOTAL, fill=FILL_OK, border=BORDER_TOTAL)
    _set_cell(ws, r_f3, 2, f"='Working File'!O{wf_tot_row}", font=FONT_TOTAL, fill=FILL_OK, border=BORDER_TOTAL, align="right", num_format=FMT_RS)
    _set_cell(ws, r_f3, 3, "PhonePe + Marked Cash/Card/Manual (Exact Received)", font=FONT_OK, fill=FILL_OK, border=BORDER_TOTAL)
    ws.merge_cells(start_row=r_f3, start_column=3, end_row=r_f3, end_column=5)

    r_f4 = r_f3 + 1
    _set_cell(ws, r_f4, 1, "POS-only Unverified (Pending Cash/Card Check)", fill=FILL_ZEBRA)
    _set_cell(
        ws,
        r_f4,
        2,
        f"=SUMIF('Working File'!R2:R{wf_end},\"POS-only*\",'Working File'!L2:L{wf_end})",
        fill=FILL_ZEBRA,
        align="right",
        num_format=FMT_RS,
    )
    _set_cell(ws, r_f4, 3, "POS-only orders not yet marked as Cash or Card", fill=FILL_ZEBRA)
    ws.merge_cells(start_row=r_f4, start_column=3, end_row=r_f4, end_column=5)

    r_f5 = r_f4 + 1
    _set_cell(ws, r_f5, 1, "MERGED GRAND TOTAL (Received + Unverified POS-only)", font=FONT_BOLD, fill=FILL_WARN)
    _set_cell(ws, r_f5, 2, f"=B{r_f3}+B{r_f4}", font=FONT_BOLD, fill=FILL_WARN, align="right", num_format=FMT_RS)
    _set_cell(ws, r_f5, 3, "PhonePe + Cash/Manual + Pending POS-only (Total Business)", fill=FILL_WARN)
    ws.merge_cells(start_row=r_f5, start_column=3, end_row=r_f5, end_column=5)

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 30
    ws.views.sheetView[0].showGridLines = True


def build_reconciliation_workbook(
    dataset: ParsedDataset,
    match_result: MatchResult,
    analytics: AnalyticsResult,
    cfg: dict[str, Any],
    phonepe_tags: dict[str, list[dict[str, Any]]] | None = None,
    working_rows: list[WorkingFileRow] | None = None,
) -> bytes:
    """Create the complete 12-sheet Excel workbook with live formulas and Arial font."""
    tags = phonepe_tags or {}
    wf_rows = working_rows if working_rows is not None else []
    wb = openpyxl.Workbook()
    wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True)

    summary_ws = wb.active
    summary_ws.title = "Summary"

    # Build detail sheets first so Summary knows exact row bounds and raw column letters.
    wf_n, wf_tot_row = _write_working_file_sheet(wb, wf_rows)
    matched_n = _write_matched_sheet(wb, match_result)
    pp_only_n = _write_phonepe_only_sheet(wb, match_result, tags, cfg)
    pos_only_n = _write_pos_only_sheet(wb, match_result)
    review_n = _write_needs_review_sheet(wb, match_result)

    items_n = len(analytics.item_rows)
    # Write Category Sales (6), Actual vs MRP (7), POS Items (8) in exact sheet order!
    _, cat_tot_row = _write_category_sales_sheet(wb, analytics, cfg, items_n)
    _write_actual_vs_mrp_sheet(wb, analytics, cfg, items_n)
    _write_pos_items_sheet(wb, analytics)

    refunds_n = _write_refunds_others_sheet(wb, dataset)
    pp_raw_cols = _write_raw_sheet(wb, "Raw PhonePe", dataset.raw_phonepe_headers, dataset.raw_phonepe_rows)
    _write_raw_sheet(wb, "Raw POS", dataset.raw_pos_headers, dataset.raw_pos_rows)

    has_tagged_pp_only = any(
        (tags.get(pp.txn_key) or tags.get(pp.phonepe_ref_id)) for pp in match_result.phonepe_only
    )

    _write_summary_sheet(
        summary_ws,
        dataset=dataset,
        match_result=match_result,
        analytics=analytics,
        matched_n=matched_n,
        pp_only_n=pp_only_n,
        pos_only_n=pos_only_n,
        review_n=review_n,
        refunds_n=refunds_n,
        cat_tot_row=cat_tot_row,
        wf_n=wf_n,
        wf_tot_row=wf_tot_row,
        pp_raw_cols=pp_raw_cols,
        pp_raw_n=len(dataset.raw_phonepe_rows),
        has_tagged_pp_only=has_tagged_pp_only,
    )

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()
