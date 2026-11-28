"""Header-based file detection and parsing for PhonePe and HeyHomie POS reports."""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, BinaryIO

import openpyxl

from src.privacy import SENSITIVE_FIELDS, get_logger
from src.ulid_decoder import IST, decode_order_id_to_ist

logger = get_logger(__name__)

PHONEPE_REQUIRED_COLS = [
    "Transaction Type",
    "Transaction UTR",
    "Total Transaction Amount",
    "Transaction Date",
    "Transaction Status",
    "UPI Amount",
    "EGV Amount",
    "Terminal Name",
]

PHONEPE_SIGNATURE_COLS = set(PHONEPE_REQUIRED_COLS) | {
    "Merchant Id",
    "Merchant Reference Id",
    "PhonePe Reference Id",
    "Wallet Amount",
    "Instrument",
}

POS_REQUIRED_COLS = [
    "order_status",
    "order_date",
    "order_id",
    "customer_name",
    "product_name",
    "quantity",
    "variant",
    "gst_percentage",
    "gst_amount",
    "net_amount",
    "order_type",
    "total_amount",
]

POS_SIGNATURE_COLS = set(POS_REQUIRED_COLS) | {
    "customer_phone",
    "shipping_charge",
    "handling_charge",
    "delivery_phone",
    "map_pin",
}

# Columns present in the manual WorkingFile sheet that should not be confused with raw POS exports.
POS_WORKING_EXTRA_COLS = {"actual order total", "amount received", "billing mismatch'"}


class FileValidationError(ValueError):
    """Raised when an uploaded report is unrecognized or missing required columns."""


@dataclass
class PhonePeTxn:
    txn_key: str
    txn_type: str
    txn_status: str
    txn_dt: datetime
    amount: float
    upi_amount: float
    egv_amount: float
    wallet_amount: float
    card_amount: float
    external_wallet_amount: float
    utr: str
    phonepe_ref_id: str
    merchant_ref_id: str
    merchant_order_id: str
    terminal_name: str
    instrument: str
    source_file: str
    raw_row: dict[str, Any] = field(default_factory=dict)


@dataclass
class PosItem:
    order_id: str
    order_date: str
    order_status: str
    customer_name: str
    product_name: str
    quantity: float
    variant: str
    gst_percentage: float
    gst_amount: float
    net_amount: float
    pos_value: float  # net_amount + gst_amount


@dataclass
class PosOrder:
    order_id: str
    order_dt: datetime
    order_date: str
    order_status: str
    customer_name: str
    order_type: str
    total_amount: float
    shipping_charge: float
    handling_charge: float
    items: list[PosItem]
    source_file: str


@dataclass
class ParsedDataset:
    phonepe_txns: list[PhonePeTxn] = field(default_factory=list)
    phonepe_other_txns: list[PhonePeTxn] = field(default_factory=list)
    pos_orders: list[PosOrder] = field(default_factory=list)
    abandoned_cart_rows_ignored: int = 0
    abandoned_cart_ids_ignored: int = 0
    raw_phonepe_headers: list[str] = field(default_factory=list)
    raw_phonepe_rows: list[dict[str, Any]] = field(default_factory=list)
    raw_pos_headers: list[str] = field(default_factory=list)
    raw_pos_rows: list[dict[str, Any]] = field(default_factory=list)
    phonepe_files: list[str] = field(default_factory=list)
    pos_files: list[str] = field(default_factory=list)


def _clean_header(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val).strip())


def _parse_float(val: Any, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "").replace("₹", "").replace("%", "")
    if not s or s.lower() in {"nan", "none", "null", "-", "cash"}:
        return default
    return float(s)


def _parse_gst_pct(val: Any) -> float:
    if val is None or str(val).strip() == "":
        return 0.0
    if isinstance(val, (int, float)):
        v = float(val)
        return v * 100.0 if 0 < v < 1 else v
    s = str(val).strip()
    if s.endswith("%"):
        return _parse_float(s[:-1], 0.0)
    v = _parse_float(s, 0.0)
    return v * 100.0 if 0 < v < 1 else v


def _parse_phonepe_datetime(val: Any) -> datetime:
    if isinstance(val, datetime):
        return val.replace(tzinfo=IST) if val.tzinfo is None else val.astimezone(IST)
    s = str(val or "").strip()
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%d-%m-%Y %H:%M:%S",
        "%d-%m-%Y %H:%M",
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%Y-%m-%dT%H:%M:%S",
    ):
        try:
            return datetime.strptime(s, fmt).replace(tzinfo=IST)
        except ValueError:
            continue
    try:
        dt = datetime.fromisoformat(s)
        return dt.replace(tzinfo=IST) if dt.tzinfo is None else dt.astimezone(IST)
    except ValueError as exc:
        raise FileValidationError(
            f"Could not read PhonePe Transaction Date '{s}'. Expected format: YYYY-MM-DD HH:MM:SS."
        ) from exc


def _read_csv_tables(raw_bytes: bytes, filename: str) -> list[tuple[str, list[str], list[dict[str, Any]]]]:
    text: str | None = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise FileValidationError(f"Could not read file '{filename}' (unsupported text encoding).")

    reader = csv.reader(io.StringIO(text))
    rows = list(reader)
    if not rows:
        raise FileValidationError(f"File '{filename}' is empty — no data rows found.")

    headers = [_clean_header(h) for h in rows[0]]
    records: list[dict[str, Any]] = []
    for r in rows[1:]:
        if not any(str(c or "").strip() for c in r):
            continue
        rec = {headers[i]: (r[i] if i < len(r) else "") for i in range(len(headers)) if headers[i]}
        records.append(rec)
    return [("csv", headers, records)]


def _read_xlsx_tables(raw_bytes: bytes, filename: str) -> list[tuple[str, list[str], list[dict[str, Any]]]]:
    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    except Exception as exc:
        raise FileValidationError(f"Could not open Excel file '{filename}': {exc}") from exc

    tables: list[tuple[str, list[str], list[dict[str, Any]]]] = []
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            row_iter = ws.iter_rows(values_only=True)
            header_row = next(row_iter, None)
            if header_row is None:
                continue
            headers = [_clean_header(h) for h in header_row]
            if not any(headers):
                continue
            records: list[dict[str, Any]] = []
            for r in row_iter:
                if r is None or not any(c is not None and str(c).strip() != "" for c in r):
                    continue
                rec = {
                    headers[i]: (r[i] if i < len(r) and r[i] is not None else "")
                    for i in range(len(headers))
                    if headers[i]
                }
                records.append(rec)
            tables.append((sheet_name, headers, records))
    finally:
        wb.close()

    if not tables:
        raise FileValidationError(f"No data sheet found in Excel file '{filename}'.")
    return tables


def detect_file_type(headers: list[str], filename: str) -> str:
    """Detect whether a header list belongs to 'phonepe' or 'pos', raising clear English errors."""
    clean = [h for h in headers if h]
    lower_to_orig = {h.lower(): h for h in clean}
    lower_set = set(lower_to_orig.keys())

    pp_hits = sum(1 for c in PHONEPE_SIGNATURE_COLS if c.lower() in lower_set)
    pos_hits = sum(1 for c in POS_SIGNATURE_COLS if c.lower() in lower_set)

    if pp_hits == 0 and pos_hits == 0:
        raise FileValidationError(
            f"Unrecognized file '{filename}'. This does not look like a PhonePe report or a HeyHomie POS report."
        )

    if pp_hits >= pos_hits:
        missing_pp = [c for c in PHONEPE_REQUIRED_COLS if c.lower() not in lower_set]
        if missing_pp:
            raise FileValidationError(
                f"PhonePe file '{filename}' is missing required column(s): {', '.join(missing_pp)}. "
                f"Please upload the complete PhonePe report."
            )
        return "phonepe"

    missing_pos = [c for c in POS_REQUIRED_COLS if c.lower() not in lower_set]
    if missing_pos:
        raise FileValidationError(
            f"POS file '{filename}' is missing required column(s): {', '.join(missing_pos)}. "
            f"Please check your HeyHomie POS export file."
        )
    return "pos"


def _header_lookup(headers: list[str]) -> dict[str, str]:
    return {h.lower(): h for h in headers if h}


def _parse_phonepe_records(
    headers: list[str],
    records: list[dict[str, Any]],
    filename: str,
) -> tuple[list[PhonePeTxn], list[PhonePeTxn], list[str], list[dict[str, Any]]]:
    hmap = _header_lookup(headers)

    def get(rec: dict[str, Any], col: str) -> Any:
        return rec.get(hmap.get(col.lower(), col), "")

    valid: list[PhonePeTxn] = []
    other: list[PhonePeTxn] = []
    raw_rows: list[dict[str, Any]] = []

    for idx, rec in enumerate(records, start=1):
        raw_rows.append(dict(rec))
        txn_type = str(get(rec, "Transaction Type")).strip()
        txn_status = str(get(rec, "Transaction Status")).strip()
        txn_dt = _parse_phonepe_datetime(get(rec, "Transaction Date"))
        amount = round(_parse_float(get(rec, "Total Transaction Amount")), 2)
        upi_amt = round(_parse_float(get(rec, "UPI Amount")), 2)
        egv_amt = round(_parse_float(get(rec, "EGV Amount")), 2)
        wallet_amt = round(_parse_float(get(rec, "Wallet Amount")), 2)
        cc_amt = round(_parse_float(get(rec, "Credit card Amount")), 2)
        dc_amt = round(_parse_float(get(rec, "Debit card Amount")), 2)
        ext_wallet_amt = round(_parse_float(get(rec, "External Wallet Amount")), 2)
        utr = str(get(rec, "Transaction UTR")).strip()
        pp_ref = str(get(rec, "PhonePe Reference Id")).strip()
        m_ref = str(get(rec, "Merchant Reference Id")).strip()
        m_oid = str(get(rec, "Merchant Order Id")).strip()
        term = str(get(rec, "Terminal Name")).strip()
        inst = str(get(rec, "Instrument")).strip()

        txn_key = utr or pp_ref or f"{txn_dt.strftime('%Y%m%d%H%M%S')}_{amount:.2f}_{idx}"
        txn = PhonePeTxn(
            txn_key=txn_key,
            txn_type=txn_type,
            txn_status=txn_status,
            txn_dt=txn_dt,
            amount=amount,
            upi_amount=upi_amt,
            egv_amount=egv_amt,
            wallet_amount=wallet_amt,
            card_amount=round(cc_amt + dc_amt, 2),
            external_wallet_amount=ext_wallet_amt,
            utr=utr,
            phonepe_ref_id=pp_ref,
            merchant_ref_id=m_ref,
            merchant_order_id=m_oid,
            terminal_name=term,
            instrument=inst,
            source_file=filename,
            raw_row=dict(rec),
        )
        if txn_status.upper() == "COMPLETED" and txn_type.upper() == "FORWARD_TRANSACTION":
            valid.append(txn)
        else:
            other.append(txn)

    clean_headers = [h for h in headers if h]
    return valid, other, clean_headers, raw_rows


def _parse_pos_records(
    headers: list[str],
    records: list[dict[str, Any]],
    filename: str,
    seen_order_ids: set[str],
) -> tuple[list[PosOrder], int, int, list[str], list[dict[str, Any]]]:
    hmap = _header_lookup(headers)

    def get(rec: dict[str, Any], col: str) -> Any:
        return rec.get(hmap.get(col.lower(), col), "")

    orders_map: dict[str, PosOrder] = {}
    abandoned_rows = 0
    abandoned_ids: set[str] = set()
    cur_oid = ""
    cur_status = ""
    cur_date = ""
    cur_customer = ""
    skip_existing_order = False

    safe_headers = [h for h in headers if h and h.lower() not in SENSITIVE_FIELDS]
    raw_safe_rows: list[dict[str, Any]] = []

    for rec in records:
        safe_rec = {k: v for k, v in rec.items() if k.lower() not in SENSITIVE_FIELDS}
        raw_safe_rows.append(safe_rec)

        oid_cell = str(get(rec, "order_id")).strip()
        status_cell = str(get(rec, "order_status")).strip()
        date_cell = str(get(rec, "order_date")).strip()
        cust_cell = str(get(rec, "customer_name")).strip()

        if oid_cell:
            cur_oid = oid_cell
            cur_status = status_cell
            cur_date = date_cell
            cur_customer = cust_cell
            skip_existing_order = cur_oid in seen_order_ids
        else:
            if status_cell:
                cur_status = status_cell
            if date_cell:
                cur_date = date_cell
            if cust_cell:
                cur_customer = cust_cell

        if not cur_oid:
            continue

        if cur_oid.lower().startswith("cart_") or cur_status.lower() == "abandoned cart":
            abandoned_rows += 1
            abandoned_ids.add(cur_oid)
            continue

        if skip_existing_order:
            continue

        if cur_oid not in orders_map:
            order_dt = decode_order_id_to_ist(cur_oid)
            orders_map[cur_oid] = PosOrder(
                order_id=cur_oid,
                order_dt=order_dt,
                order_date=cur_date or order_dt.strftime("%Y-%m-%d"),
                order_status=cur_status,
                customer_name=cur_customer,
                order_type=str(get(rec, "order_type")).strip(),
                total_amount=round(_parse_float(get(rec, "total_amount")), 2),
                shipping_charge=round(_parse_float(get(rec, "shipping_charge")), 2),
                handling_charge=round(_parse_float(get(rec, "handling_charge")), 2),
                items=[],
                source_file=filename,
            )

        net_amt = _parse_float(get(rec, "net_amount"))
        gst_amt = _parse_float(get(rec, "gst_amount"))
        qty = _parse_float(get(rec, "quantity"), 1.0)
        if qty == 0.0:
            qty = 1.0
        item = PosItem(
            order_id=cur_oid,
            order_date=cur_date,
            order_status=cur_status,
            customer_name=cur_customer,
            product_name=str(get(rec, "product_name")).strip(),
            quantity=qty,
            variant=str(get(rec, "variant")).strip(),
            gst_percentage=_parse_gst_pct(get(rec, "gst_percentage")),
            gst_amount=gst_amt,
            net_amount=net_amt,
            pos_value=net_amt + gst_amt,
        )
        orders_map[cur_oid].items.append(item)

    return list(orders_map.values()), abandoned_rows, len(abandoned_ids), safe_headers, raw_safe_rows


def load_files(file_inputs: list[Path | str | tuple[str, bytes]]) -> ParsedDataset:
    """Detect and parse any combination of PhonePe & POS CSV/XLSX files."""
    dataset = ParsedDataset()
    seen_pp_keys: set[str] = set()
    seen_pos_orders: set[str] = set()

    for item in file_inputs:
        if isinstance(item, tuple):
            filename, raw_bytes = item
        else:
            p = Path(item)
            filename = p.name
            raw_bytes = p.read_bytes()

        ext = Path(filename).suffix.lower()
        if ext == ".csv":
            tables = _read_csv_tables(raw_bytes, filename)
        elif ext in {".xlsx", ".xlsm"}:
            tables = _read_xlsx_tables(raw_bytes, filename)
        else:
            raise FileValidationError(
                f"File format '{ext}' for '{filename}' is not supported. Please upload .csv or .xlsx files only."
            )

        # If an Excel workbook contains both a raw POS sheet and a manual WorkingFile sheet,
        # prefer the raw POS sheet(s) so manual annotations aren't double-loaded.
        if len(tables) > 1:
            non_working = [
                t for t in tables
                if not any(h.lower() in POS_WORKING_EXTRA_COLS for h in t[1])
                and "working" not in t[0].lower()
            ]
            if non_working:
                tables = non_working

        file_kind_recorded: set[str] = set()
        for sheet_name, headers, records in tables:
            if not records:
                continue
            kind = detect_file_type(headers, filename)
            if kind == "phonepe":
                valid, other, raw_headers, raw_rows = _parse_phonepe_records(headers, records, filename)
                if not dataset.raw_phonepe_headers:
                    dataset.raw_phonepe_headers = raw_headers
                for t in valid:
                    dedup_id = t.phonepe_ref_id or t.txn_key
                    if dedup_id in seen_pp_keys:
                        continue
                    seen_pp_keys.add(dedup_id)
                    dataset.phonepe_txns.append(t)
                    dataset.raw_phonepe_rows.append(t.raw_row)
                for t in other:
                    dedup_id = t.phonepe_ref_id or t.txn_key
                    if dedup_id in seen_pp_keys:
                        continue
                    seen_pp_keys.add(dedup_id)
                    dataset.phonepe_other_txns.append(t)
                    dataset.raw_phonepe_rows.append(t.raw_row)
                if "phonepe" not in file_kind_recorded:
                    dataset.phonepe_files.append(filename)
                    file_kind_recorded.add("phonepe")
                logger.info("Parsed PhonePe file %s (%s): %d valid, %d other", filename, sheet_name, len(valid), len(other))
            else:
                orders, ab_rows, ab_ids, safe_headers, raw_safe_rows = _parse_pos_records(
                    headers, records, filename, seen_pos_orders
                )
                if not dataset.raw_pos_headers:
                    dataset.raw_pos_headers = safe_headers
                for o in orders:
                    seen_pos_orders.add(o.order_id)
                    dataset.pos_orders.append(o)
                dataset.abandoned_cart_rows_ignored += ab_rows
                dataset.abandoned_cart_ids_ignored += ab_ids
                dataset.raw_pos_rows.extend(raw_safe_rows)
                if "pos" not in file_kind_recorded:
                    dataset.pos_files.append(filename)
                    file_kind_recorded.add("pos")
                logger.info(
                    "Parsed POS file %s (%s): %d orders, %d abandoned cart rows ignored",
                    filename,
                    sheet_name,
                    len(orders),
                    ab_rows,
                )

    if not dataset.phonepe_files:
        raise FileValidationError("No PhonePe report found. Please also upload a PhonePe CSV/Excel report.")
    if not dataset.pos_files:
        raise FileValidationError("No HeyHomie POS report found. Please also upload a POS Excel/CSV report.")

    return dataset
