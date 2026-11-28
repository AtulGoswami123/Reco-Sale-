"""Item-level Actual Sale allocation, category classification, MRP & discount analytics."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from src.matcher import MatchResult


@dataclass
class ReconciledItemRow:
    source: str  # "POS Matched" or "PhonePe-only Tag"
    order_id: str
    order_date: str
    customer_name: str
    utr: str
    product_name: str
    variant: str
    category: str
    is_unknown_category: bool
    quantity: float
    pos_net_amount: float
    pos_gst_amount: float
    pos_value: float  # net + gst
    actual_sale: float
    mrp_unit: float | None
    mrp_total: float | None
    discount_rs: float | None
    discount_pct: float | None
    match_type: str


@dataclass
class CategorySummaryRow:
    category: str
    item_count: int
    total_qty: float
    pos_value_total: float
    actual_sale_total: float
    mrp_total: float
    discount_rs_total: float
    discount_pct: float | None
    items_with_mrp: int
    items_missing_mrp: int


@dataclass
class AnalyticsResult:
    item_rows: list[ReconciledItemRow] = field(default_factory=list)
    category_summary: list[CategorySummaryRow] = field(default_factory=list)
    unknown_products: list[str] = field(default_factory=list)
    missing_mrp_products: list[str] = field(default_factory=list)


@dataclass
class WorkingFileRow:
    order_status: str
    order_date: str
    sort_ts: float
    order_id: str
    customer_name: str
    product_name: str
    category: str
    quantity: float
    variant: str
    gst_percentage: float
    gst_amount: float
    net_amount: float
    pos_order_total: float  # Non-zero only on first row of POS order
    actual_charged_per_product: float
    is_first_order_row: bool
    order_item_count: int
    amount_received: float | None  # Non-None only on first row of order/txn
    payment_status: str
    utr: str
    time_ist: str
    egv_amount: float


def classify_product(product_name: str, cfg: dict[str, Any]) -> tuple[str, bool]:
    """Return ``(category_name, is_unknown_new_product)`` using editable rules & overrides."""
    name = (product_name or "").strip()
    overrides: dict[str, str] = cfg.get("product_category_overrides", {})
    if name in overrides:
        return overrides[name], False

    for rule in cfg.get("category_rules", []):
        cat = rule.get("category", "")
        mtype = rule.get("match_type", "contains")
        cs = bool(rule.get("case_sensitive", False))

        if mtype == "starts_or_ends":
            sw = rule.get("starts_with", "")
            ew = rule.get("ends_with", "")
            target = name if cs else name.lower()
            sw_c = sw if cs else sw.lower()
            ew_c = ew if cs else ew.lower()
            if (sw_c and target.startswith(sw_c)) or (ew_c and target.endswith(ew_c)):
                return cat, False
        elif mtype == "contains":
            pat = rule.get("pattern", "")
            target = name if cs else name.lower()
            pat_c = pat if cs else pat.lower()
            if pat_c and pat_c in target:
                return cat, False
        elif mtype == "starts_with":
            pat = rule.get("pattern", "")
            target = name if cs else name.lower()
            pat_c = pat if cs else pat.lower()
            if pat_c and target.startswith(pat_c):
                return cat, False
        elif mtype == "ends_with":
            pat = rule.get("pattern", "")
            target = name if cs else name.lower()
            pat_c = pat if cs else pat.lower()
            if pat_c and target.endswith(pat_c):
                return cat, False
        elif mtype == "exact":
            pat = rule.get("pattern", "")
            target = name if cs else name.lower()
            pat_c = pat if cs else pat.lower()
            if pat_c and target == pat_c:
                return cat, False

    default_cat = cfg.get("default_category", "Other (Laddu/Chakli)")
    known_kw = [kw.lower() for kw in cfg.get("known_default_keywords", ["laddu", "chakli"])]
    is_known_default = any(kw in name.lower() for kw in known_kw)
    return default_cat, (not is_known_default and bool(name))


def lookup_unit_mrp(product_name: str, variant: str, cfg: dict[str, Any]) -> float | None:
    """Resolve per-unit MRP from exact overrides or pre-filled KK rules."""
    name = (product_name or "").strip()
    mrp_cfg = cfg.get("mrp_master", {})
    exact: dict[str, Any] = mrp_cfg.get("exact", {})
    if name in exact and exact[name] is not None and float(exact[name]) > 0:
        return float(exact[name])

    for pat_rule in mrp_cfg.get("patterns", []):
        mtype = pat_rule.get("match_type", "")
        pat = pat_rule.get("pattern", "")
        mrp_val = float(pat_rule.get("mrp", 0))
        if mrp_val <= 0 or not pat:
            continue
        if mtype == "ends_with" and name.endswith(pat):
            return mrp_val
        if mtype == "starts_with" and name.startswith(pat):
            return mrp_val
        if mtype == "contains" and pat.lower() in name.lower():
            return mrp_val
        if mtype == "exact_ci" and name.lower() == pat.lower():
            return mrp_val

    # Variant fallback for KK podis if product suffix/prefix wasn't present.
    v_low = (variant or "").strip().lower()
    if "podi" in name.lower():
        if "75g" in v_low:
            return 135.0
        if "pouch" in v_low:
            return 100.0

    return None


def _allocate_proportional_amounts(total_actual: float, pos_values: list[float]) -> list[float]:
    """Allocate ``total_actual`` proportionally to ``pos_values``, preserving exact sum to 2 decimals."""
    n = len(pos_values)
    if n == 0:
        return []
    pos_sum = sum(pos_values)
    if pos_sum <= 0:
        # Equal fallback if all item POS values are zero
        even = round(total_actual / n, 2)
        allocs = [even] * n
        allocs[-1] = round(total_actual - sum(allocs[:-1]), 2)
        return allocs

    raw = [total_actual * (pv / pos_sum) for pv in pos_values]
    rounded = [round(v, 2) for v in raw]
    residual = round(total_actual - sum(rounded), 2)
    if abs(residual) > 0:
        max_idx = max(range(n), key=lambda i: pos_values[i])
        rounded[max_idx] = round(rounded[max_idx] + residual, 2)
    return rounded


def compute_analytics(
    match_result: MatchResult,
    cfg: dict[str, Any],
    *,
    phonepe_tags: dict[str, list[dict[str, Any]]] | None = None,
) -> AnalyticsResult:
    """Build item-level Actual Sale, MRP, Discount, Category Summary, and Unknown Products."""
    item_rows: list[ReconciledItemRow] = []
    unknown_set: set[str] = set()
    missing_mrp_set: set[str] = set()

    for m in match_result.matched:
        pos = m.pos
        pp = m.phonepe
        pos_values = [it.pos_value for it in pos.items]
        actuals = _allocate_proportional_amounts(pp.amount, pos_values)

        for it, act in zip(pos.items, actuals):
            cat, is_unknown = classify_product(it.product_name, cfg)
            if is_unknown:
                unknown_set.add(it.product_name)
            mrp_unit = lookup_unit_mrp(it.product_name, it.variant, cfg)
            if mrp_unit is not None:
                mrp_total = round(mrp_unit * it.quantity, 2)
                disc_rs = round(mrp_total - act, 2)
                disc_pct = round(disc_rs / mrp_total, 4) if mrp_total > 0 else 0.0
            else:
                mrp_total = None
                disc_rs = None
                disc_pct = None
                if it.product_name:
                    missing_mrp_set.add(it.product_name)

            item_rows.append(
                ReconciledItemRow(
                    source="POS Matched",
                    order_id=pos.order_id,
                    order_date=pos.order_date,
                    customer_name=pos.customer_name,
                    utr=pp.utr,
                    product_name=it.product_name,
                    variant=it.variant,
                    category=cat,
                    is_unknown_category=is_unknown,
                    quantity=it.quantity,
                    pos_net_amount=round(it.net_amount, 2),
                    pos_gst_amount=round(it.gst_amount, 2),
                    pos_value=round(it.pos_value, 2),
                    actual_sale=act,
                    mrp_unit=mrp_unit,
                    mrp_total=mrp_total,
                    discount_rs=disc_rs,
                    discount_pct=disc_pct,
                    match_type=m.match_type,
                )
            )

    # Optional: include PhonePe-only tagged sales once owner tags them in UI.
    if phonepe_tags:
        for pp in match_result.phonepe_only:
            tag_items = phonepe_tags.get(pp.txn_key) or phonepe_tags.get(pp.phonepe_ref_id) or []
            if not tag_items:
                continue
            tag_prices = [float(t.get("selling_price") or 0) * float(t.get("qty") or 1) for t in tag_items]
            # If user entered explicit selling prices summing to pp.amount, allocate directly;
            # otherwise allocate pp.amount proportionally.
            if abs(sum(tag_prices) - pp.amount) <= 0.05:
                actuals = [round(p, 2) for p in tag_prices]
            else:
                actuals = _allocate_proportional_amounts(pp.amount, tag_prices)

            for t, act in zip(tag_items, actuals):
                pname = str(t.get("product_name", "")).strip()
                qty = float(t.get("qty") or 1)
                explicit_cat = str(t.get("category") or "").strip()
                if explicit_cat:
                    cat, is_unknown = explicit_cat, False
                else:
                    cat, is_unknown = classify_product(pname, cfg)
                if is_unknown:
                    unknown_set.add(pname)
                mrp_unit = lookup_unit_mrp(pname, str(t.get("variant") or ""), cfg)
                if mrp_unit is not None:
                    mrp_total = round(mrp_unit * qty, 2)
                    disc_rs = round(mrp_total - act, 2)
                    disc_pct = round(disc_rs / mrp_total, 4) if mrp_total > 0 else 0.0
                else:
                    mrp_total = None
                    disc_rs = None
                    disc_pct = None
                    if pname:
                        missing_mrp_set.add(pname)

                item_rows.append(
                    ReconciledItemRow(
                        source="PhonePe-only Tag",
                        order_id=f"TAGGED_{pp.utr}",
                        order_date=pp.txn_dt.strftime("%Y-%m-%d"),
                        customer_name="",
                        utr=pp.utr,
                        product_name=pname,
                        variant=str(t.get("variant") or ""),
                        category=cat,
                        is_unknown_category=is_unknown,
                        quantity=qty,
                        pos_net_amount=0.0,
                        pos_gst_amount=0.0,
                        pos_value=0.0,
                        actual_sale=act,
                        mrp_unit=mrp_unit,
                        mrp_total=mrp_total,
                        discount_rs=disc_rs,
                        discount_pct=disc_pct,
                        match_type="PhonePe-only Tagged",
                    )
                )

    # Category aggregation (deterministic order: configured categories first, then default).
    cat_order: list[str] = []
    for r in cfg.get("category_rules", []):
        c = r.get("category", "")
        if c and c not in cat_order:
            cat_order.append(c)
    default_cat = cfg.get("default_category", "Other (Laddu/Chakli)")
    if default_cat not in cat_order:
        cat_order.append(default_cat)
    for row in item_rows:
        if row.category not in cat_order:
            cat_order.append(row.category)

    cat_summary: list[CategorySummaryRow] = []
    for cat in cat_order:
        rows = [r for r in item_rows if r.category == cat]
        if not rows:
            continue
        with_mrp = [r for r in rows if r.mrp_total is not None]
        mrp_sum = round(sum(r.mrp_total for r in with_mrp if r.mrp_total is not None), 2)
        act_with_mrp = round(sum(r.actual_sale for r in with_mrp), 2)
        disc_sum = round(mrp_sum - act_with_mrp, 2) if with_mrp else 0.0
        disc_pct = round(disc_sum / mrp_sum, 4) if mrp_sum > 0 else None

        cat_summary.append(
            CategorySummaryRow(
                category=cat,
                item_count=len(rows),
                total_qty=round(sum(r.quantity for r in rows), 2),
                pos_value_total=round(sum(r.pos_value for r in rows), 2),
                actual_sale_total=round(sum(r.actual_sale for r in rows), 2),
                mrp_total=mrp_sum,
                discount_rs_total=disc_sum,
                discount_pct=disc_pct,
                items_with_mrp=len(with_mrp),
                items_missing_mrp=len(rows) - len(with_mrp),
            )
        )

    return AnalyticsResult(
        item_rows=item_rows,
        category_summary=cat_summary,
        unknown_products=sorted(unknown_set),
        missing_mrp_products=sorted(missing_mrp_set),
    )


def build_working_file_rows(
    match_result: MatchResult,
    cfg: dict[str, Any],
    *,
    phonepe_tags: dict[str, list[dict[str, Any]]] | None = None,
    pos_payments: dict[str, dict[str, Any]] | None = None,
    extra_payments: list[dict[str, Any]] | None = None,
) -> list[WorkingFileRow]:
    """Build a unified WorkingFile-style list combining Matched, Needs Review, PhonePe-only, and POS-only."""
    tags = phonepe_tags or {}
    pos_pay = pos_payments or {}
    extras = extra_payments or []

    groups: list[tuple[float, list[WorkingFileRow]]] = []

    # 1. Matched POS orders
    for m in match_result.matched:
        pos = m.pos
        pp = m.phonepe
        pos_vals = [it.pos_value for it in pos.items]
        actuals = _allocate_proportional_amounts(pp.amount, pos_vals)
        n_items = len(pos.items)
        status_label = (
            "PhonePe - Exact" if m.match_type == "Exact" else "PhonePe - GST Not Collected"
        )
        grp: list[WorkingFileRow] = []
        for idx, (it, act) in enumerate(zip(pos.items, actuals)):
            cat, _ = classify_product(it.product_name, cfg)
            is_first = idx == 0
            grp.append(
                WorkingFileRow(
                    order_status=pos.order_status or "pending",
                    order_date=pos.order_date,
                    sort_ts=pp.txn_dt.timestamp(),
                    order_id=pos.order_id,
                    customer_name=pos.customer_name,
                    product_name=it.product_name,
                    category=cat,
                    quantity=it.quantity,
                    variant=it.variant or "-",
                    gst_percentage=it.gst_percentage,
                    gst_amount=round(it.gst_amount, 2),
                    net_amount=round(it.net_amount, 2),
                    pos_order_total=round(pos.total_amount, 2) if is_first else 0.0,
                    actual_charged_per_product=act,
                    is_first_order_row=is_first,
                    order_item_count=n_items,
                    amount_received=round(pp.amount, 2) if is_first else None,
                    payment_status=status_label,
                    utr=pp.utr,
                    time_ist=pp.txn_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    egv_amount=round(pp.egv_amount, 2) if is_first else 0.0,
                )
            )
        groups.append((pp.txn_dt.timestamp(), grp))

    # 2. Needs Review (close time, different amount)
    for nr in match_result.needs_review:
        pos = nr.pos
        pp = nr.phonepe
        pos_vals = [it.pos_value for it in pos.items]
        actuals = _allocate_proportional_amounts(pp.amount, pos_vals)
        n_items = len(pos.items)
        grp = []
        for idx, (it, act) in enumerate(zip(pos.items, actuals)):
            cat, _ = classify_product(it.product_name, cfg)
            is_first = idx == 0
            grp.append(
                WorkingFileRow(
                    order_status=pos.order_status or "pending",
                    order_date=pos.order_date,
                    sort_ts=pp.txn_dt.timestamp(),
                    order_id=pos.order_id,
                    customer_name=pos.customer_name,
                    product_name=it.product_name,
                    category=cat,
                    quantity=it.quantity,
                    variant=it.variant or "-",
                    gst_percentage=it.gst_percentage,
                    gst_amount=round(it.gst_amount, 2),
                    net_amount=round(it.net_amount, 2),
                    pos_order_total=round(pos.total_amount, 2) if is_first else 0.0,
                    actual_charged_per_product=act,
                    is_first_order_row=is_first,
                    order_item_count=n_items,
                    amount_received=round(pp.amount, 2) if is_first else None,
                    payment_status="Needs Review (Amount Diff)",
                    utr=pp.utr,
                    time_ist=pp.txn_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    egv_amount=round(pp.egv_amount, 2) if is_first else 0.0,
                )
            )
        groups.append((pp.txn_dt.timestamp(), grp))

    # 3. PhonePe-only (MISSED IN POS)
    for pp in match_result.phonepe_only:
        tag_items = tags.get(pp.txn_key) or tags.get(pp.phonepe_ref_id) or []
        grp = []
        if tag_items:
            tag_prices = [float(t.get("selling_price") or 0) * float(t.get("qty") or 1) for t in tag_items]
            if abs(sum(tag_prices) - pp.amount) <= 0.05:
                actuals = [round(p, 2) for p in tag_prices]
            else:
                actuals = _allocate_proportional_amounts(pp.amount, tag_prices)
            n_items = len(tag_items)
            for idx, (t, act) in enumerate(zip(tag_items, actuals)):
                pname = str(t.get("product_name", "")).strip()
                explicit_cat = str(t.get("category") or "").strip()
                cat = explicit_cat if explicit_cat else classify_product(pname, cfg)[0]
                is_first = idx == 0
                grp.append(
                    WorkingFileRow(
                        order_status="phonepe_only",
                        order_date=pp.txn_dt.strftime("%Y-%m-%d"),
                        sort_ts=pp.txn_dt.timestamp(),
                        order_id="MISSED IN POS",
                        customer_name="",
                        product_name=pname,
                        category=cat,
                        quantity=float(t.get("qty") or 1),
                        variant=str(t.get("variant") or "-"),
                        gst_percentage=0.0,
                        gst_amount=0.0,
                        net_amount=0.0,
                        pos_order_total=0.0,
                        actual_charged_per_product=act,
                        is_first_order_row=is_first,
                        order_item_count=n_items,
                        amount_received=round(pp.amount, 2) if is_first else None,
                        payment_status="PhonePe-only (Tagged)",
                        utr=pp.utr,
                        time_ist=pp.txn_dt.strftime("%Y-%m-%d %H:%M:%S"),
                        egv_amount=round(pp.egv_amount, 2) if is_first else 0.0,
                    )
                )
        else:
            grp.append(
                WorkingFileRow(
                    order_status="phonepe_only",
                    order_date=pp.txn_dt.strftime("%Y-%m-%d"),
                    sort_ts=pp.txn_dt.timestamp(),
                    order_id="MISSED IN POS",
                    customer_name="",
                    product_name="[PhonePe-only — Tag Product]",
                    category="Uncategorised (PhonePe-only)",
                    quantity=1.0,
                    variant="-",
                    gst_percentage=0.0,
                    gst_amount=0.0,
                    net_amount=0.0,
                    pos_order_total=0.0,
                    actual_charged_per_product=round(pp.amount, 2),
                    is_first_order_row=True,
                    order_item_count=1,
                    amount_received=round(pp.amount, 2),
                    payment_status="PhonePe-only (Missed in POS)",
                    utr=pp.utr,
                    time_ist=pp.txn_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    egv_amount=round(pp.egv_amount, 2),
                )
            )
        groups.append((pp.txn_dt.timestamp(), grp))

    # 4. POS-only (Cash / Card / Unpaid Check)
    for pos in match_result.pos_only:
        saved = pos_pay.get(pos.order_id, {})
        mode = str(saved.get("mode") or "").strip()
        recd_raw = saved.get("amount_received")
        recd = float(recd_raw) if (recd_raw is not None and mode and mode != "Pending") else 0.0
        pos_vals = [it.pos_value for it in pos.items]
        actuals = _allocate_proportional_amounts(recd, pos_vals) if recd > 0 else [0.0] * len(pos.items)
        n_items = len(pos.items)
        status_label = (
            f"{mode} (Marked)" if (mode and mode != "Pending" and recd > 0) else "POS-only (Cash/Card Check)"
        )
        grp = []
        for idx, (it, act) in enumerate(zip(pos.items, actuals)):
            cat, _ = classify_product(it.product_name, cfg)
            is_first = idx == 0
            grp.append(
                WorkingFileRow(
                    order_status=pos.order_status or "pending",
                    order_date=pos.order_date,
                    sort_ts=pos.order_dt.timestamp(),
                    order_id=pos.order_id,
                    customer_name=pos.customer_name,
                    product_name=it.product_name,
                    category=cat,
                    quantity=it.quantity,
                    variant=it.variant or "-",
                    gst_percentage=it.gst_percentage,
                    gst_amount=round(it.gst_amount, 2),
                    net_amount=round(it.net_amount, 2),
                    pos_order_total=round(pos.total_amount, 2) if is_first else 0.0,
                    actual_charged_per_product=act,
                    is_first_order_row=is_first,
                    order_item_count=n_items,
                    amount_received=round(recd, 2) if is_first else None,
                    payment_status=status_label,
                    utr=mode if mode else "",
                    time_ist=pos.order_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    egv_amount=0.0,
                )
            )
        groups.append((pos.order_dt.timestamp(), grp))

    # 5. Optional Extra Manual Payments (outside PhonePe & POS)
    for idx, ex in enumerate(extras):
        amt = float(ex.get("amount") or 0)
        if amt <= 0:
            continue
        pname = str(ex.get("product_name") or ex.get("note") or "Manual Counter Sale").strip()
        mode = str(ex.get("mode") or "CASH").strip()
        dt_str = str(ex.get("date") or "").strip()
        cat = str(ex.get("category") or "").strip() or classify_product(pname, cfg)[0]
        groups.append((
            0.0 - idx,
            [
                WorkingFileRow(
                    order_status="manual",
                    order_date=dt_str,
                    sort_ts=0.0,
                    order_id="MANUAL ENTRY",
                    customer_name=str(ex.get("customer_name") or ""),
                    product_name=pname,
                    category=cat,
                    quantity=float(ex.get("qty") or 1),
                    variant="-",
                    gst_percentage=0.0,
                    gst_amount=0.0,
                    net_amount=0.0,
                    pos_order_total=0.0,
                    actual_charged_per_product=round(amt, 2),
                    is_first_order_row=True,
                    order_item_count=1,
                    amount_received=round(amt, 2),
                    payment_status=f"Extra {mode} (Manual)",
                    utr=mode,
                    time_ist=dt_str,
                    egv_amount=0.0,
                )
            ],
        ))

    groups.sort(key=lambda g: g[0], reverse=True)
    flattened: list[WorkingFileRow] = []
    for _, grp in groups:
        flattened.extend(grp)
    return flattened
