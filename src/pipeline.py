"""End-to-end reconciliation pipeline connecting parsers, matcher, analytics, Excel, and history."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from src.analytics import AnalyticsResult, WorkingFileRow, build_working_file_rows, compute_analytics
from src.config_store import ConfigStore
from src.excel_builder import build_reconciliation_workbook
from src.matcher import MatchResult, reconcile_transactions
from src.parsers import ParsedDataset, load_files
from src.privacy import get_logger

logger = get_logger(__name__)


@dataclass
class ReconciliationOutput:
    dataset: ParsedDataset
    match_result: MatchResult
    analytics: AnalyticsResult
    working_file_rows: list[WorkingFileRow]
    excel_bytes: bytes
    excel_filename: str
    summary_metrics: dict[str, Any]
    dates_covered: list[str]
    history_record: dict[str, Any] | None = None


def build_excel_filename(dates_covered: list[str]) -> str:
    if not dates_covered:
        return "Reconciliation_Output.xlsx"
    if len(dates_covered) == 1:
        d = dates_covered[0].replace("-", "")
        return f"Reconciliation_{d}.xlsx"
    return f"Reconciliation_{dates_covered[0].replace('-', '')}_to_{dates_covered[-1].replace('-', '')}.xlsx"


def run_reconciliation(
    file_inputs: list[Path | str | tuple[str, bytes]],
    *,
    store: ConfigStore | None = None,
    save_to_history: bool = True,
) -> ReconciliationOutput:
    """Run full reconciliation pipeline and optionally record run in history."""
    cfg_store = store or ConfigStore()
    cfg = cfg_store.load_config()
    tags = cfg_store.load_tags()
    pos_payments = cfg_store.load_pos_payments()
    extra_payments = cfg_store.load_extra_payments()

    dataset = load_files(file_inputs)
    match_result = reconcile_transactions(
        dataset.phonepe_txns,
        dataset.pos_orders,
        match_min_seconds=float(cfg.get("match_min_seconds", -60)),
        match_max_seconds=float(cfg.get("match_max_seconds", 600)),
        review_min_seconds=float(cfg.get("review_min_seconds", -60)),
        review_max_seconds=float(cfg.get("review_max_seconds", 300)),
        gst_rate_pct=float(cfg.get("gst_rate_pct", 5.0)),
        exact_tolerance_rs=float(cfg.get("exact_tolerance_rs", 0.01)),
        gst_tolerance_rs=float(cfg.get("gst_tolerance_rs", 0.06)),
    )
    analytics = compute_analytics(match_result, cfg, phonepe_tags=tags)
    working_rows = build_working_file_rows(
        match_result,
        cfg,
        phonepe_tags=tags,
        pos_payments=pos_payments,
        extra_payments=extra_payments,
    )
    excel_bytes = build_reconciliation_workbook(
        dataset,
        match_result,
        analytics,
        cfg,
        phonepe_tags=tags,
        working_rows=working_rows,
    )

    dates_covered = sorted(
        {t.txn_dt.strftime("%Y-%m-%d") for t in dataset.phonepe_txns}
        | {o.order_date for o in dataset.pos_orders if o.order_date}
    )
    excel_filename = build_excel_filename(dates_covered)

    pp_total = round(sum(t.amount for t in dataset.phonepe_txns), 2)
    pp_upi = round(sum(t.upi_amount for t in dataset.phonepe_txns), 2)
    pp_egv = round(sum(t.egv_amount for t in dataset.phonepe_txns), 2)
    pos_total = round(sum(o.total_amount for o in dataset.pos_orders), 2)
    cash_marked_total = round(
        sum(
            r.amount_received or 0.0
            for r in working_rows
            if r.is_first_order_row and ("Marked" in r.payment_status or "Extra" in r.payment_status)
        ),
        2,
    )
    final_received_total = round(
        sum(r.amount_received or 0.0 for r in working_rows if r.is_first_order_row),
        2,
    )
    unmarked_pos_only_total = round(
        sum(r.pos_order_total for r in working_rows if r.is_first_order_row and "POS-only" in r.payment_status),
        2,
    )
    merged_grand_total = round(final_received_total + unmarked_pos_only_total, 2)

    summary_metrics = {
        "phonepe_count": len(dataset.phonepe_txns),
        "phonepe_total": pp_total,
        "phonepe_upi_total": pp_upi,
        "phonepe_egv_total": pp_egv,
        "phonepe_other_count": len(dataset.phonepe_other_txns),
        "pos_count": len(dataset.pos_orders),
        "pos_total": pos_total,
        "abandoned_cart_rows_ignored": dataset.abandoned_cart_rows_ignored,
        "abandoned_cart_ids_ignored": dataset.abandoned_cart_ids_ignored,
        "matched_count": len(match_result.matched),
        "exact_count": match_result.exact_count,
        "gst_count": match_result.gst_count,
        "matched_phonepe_total": match_result.matched_phonepe_total,
        "gst_gap_total": match_result.gst_gap_total,
        "needs_review_count": len(match_result.needs_review),
        "phonepe_only_count": len(match_result.phonepe_only),
        "phonepe_only_total": match_result.phonepe_only_total,
        "pos_only_count": len(match_result.pos_only),
        "pos_only_total": match_result.pos_only_total,
        "cash_marked_total": cash_marked_total,
        "final_received_total": final_received_total,
        "merged_grand_total": merged_grand_total,
        "unknown_products": analytics.unknown_products,
        "category_totals": {c.category: c.actual_sale_total for c in analytics.category_summary},
    }

    logger.info(
        "Reconciliation complete for dates %s: PP=%d (Rs%.2f), POS=%d (Rs%.2f), Matched=%d, Review=%d, PP-only=%d, POS-only=%d",
        ",".join(dates_covered),
        summary_metrics["phonepe_count"],
        pp_total,
        summary_metrics["pos_count"],
        pos_total,
        summary_metrics["matched_count"],
        summary_metrics["needs_review_count"],
        summary_metrics["phonepe_only_count"],
        summary_metrics["pos_only_count"],
    )

    history_record = None
    if save_to_history:
        history_record = cfg_store.save_run(
            excel_bytes=excel_bytes,
            excel_filename=excel_filename,
            phonepe_filenames=dataset.phonepe_files,
            pos_filenames=dataset.pos_files,
            dates_covered=dates_covered,
            summary_metrics=summary_metrics,
        )

    return ReconciliationOutput(
        dataset=dataset,
        match_result=match_result,
        analytics=analytics,
        working_file_rows=working_rows,
        excel_bytes=excel_bytes,
        excel_filename=excel_filename,
        summary_metrics=summary_metrics,
        dates_covered=dates_covered,
        history_record=history_record,
    )
