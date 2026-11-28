"""Sales Reconciliation Tool — Simple English Streamlit App for Retail Shop Owners."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

from src.analytics import build_working_file_rows, classify_product, compute_analytics
from src.config_store import ConfigStore
from src.excel_builder import build_reconciliation_workbook
from src.parsers import FileValidationError
from src.pipeline import ReconciliationOutput, run_reconciliation
from src.watcher import WatchFolderService, list_inbox_files, scan_and_process_watch_folder

st.set_page_config(
    page_title="Sales Reconciliation Tool",
    page_icon="🧾",
    layout="wide",
)

st.markdown(
    """
    <style>
      .stApp { background-color: #f8fafc; }
      .hero-box {
        background: linear-gradient(135deg, #1e3a8a 0%, #2563eb 100%);
        color: white;
        padding: 1.1rem 1.4rem;
        border-radius: 12px;
        margin-bottom: 1rem;
      }
      .hero-box h1 { margin: 0; font-size: 1.7rem; color: white; }
      .hero-box p { margin: 0.35rem 0 0 0; opacity: 0.92; font-size: 0.98rem; }
      .status-pill-ok {
        background: #dcfce7; color: #166534; padding: 0.45rem 0.85rem;
        border-radius: 8px; font-weight: 600; border: 1px solid #86efac;
      }
      .status-pill-warn {
        background: #fef3c7; color: #92400e; padding: 0.45rem 0.85rem;
        border-radius: 8px; font-weight: 600; border: 1px solid #fcd34d;
      }
      .status-pill-check {
        background: #fee2e2; color: #991b1b; padding: 0.45rem 0.85rem;
        border-radius: 8px; font-weight: 600; border: 1px solid #fca5a5;
      }
      .merged-banner {
        background: #eff6ff; color: #1e3a8a; padding: 0.85rem 1.1rem;
        border-radius: 10px; border: 1.5px solid #93c5fd; margin: 0.6rem 0;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


def _get_store() -> ConfigStore:
    if "cfg_store" not in st.session_state:
        st.session_state["cfg_store"] = ConfigStore()
    return st.session_state["cfg_store"]


def _rebuild_current_output_with_latest_config(store: ConfigStore) -> None:
    """Re-run analytics, Working File, and Excel generation after tag/Cash/MRP/rule edits."""
    out: ReconciliationOutput | None = st.session_state.get("last_output")
    if out is None:
        return
    cfg = store.load_config()
    tags = store.load_tags()
    pos_payments = store.load_pos_payments()
    extra_payments = store.load_extra_payments()

    analytics = compute_analytics(out.match_result, cfg, phonepe_tags=tags)
    working_rows = build_working_file_rows(
        out.match_result,
        cfg,
        phonepe_tags=tags,
        pos_payments=pos_payments,
        extra_payments=extra_payments,
    )
    excel_bytes = build_reconciliation_workbook(
        out.dataset,
        out.match_result,
        analytics,
        cfg,
        phonepe_tags=tags,
        working_rows=working_rows,
    )
    out.analytics = analytics
    out.working_file_rows = working_rows
    out.excel_bytes = excel_bytes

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
    unmarked_pos_only = round(
        sum(r.pos_order_total for r in working_rows if r.is_first_order_row and "POS-only" in r.payment_status),
        2,
    )
    out.summary_metrics["cash_marked_total"] = cash_marked_total
    out.summary_metrics["final_received_total"] = final_received_total
    out.summary_metrics["merged_grand_total"] = round(final_received_total + unmarked_pos_only, 2)
    out.summary_metrics["unknown_products"] = analytics.unknown_products
    out.summary_metrics["category_totals"] = {c.category: c.actual_sale_total for c in analytics.category_summary}
    st.session_state["last_output"] = out


def _with_total_row(
    df: pd.DataFrame,
    label_col: str,
    sum_cols: list[str],
    extra_labels: dict[str, Any] | None = None,
) -> pd.DataFrame:
    if df.empty:
        return df
    tot: dict[str, Any] = {col: "" for col in df.columns}
    tot[label_col] = "TOTAL"
    for col in sum_cols:
        if col in df.columns:
            tot[col] = round(float(pd.to_numeric(df[col], errors="coerce").fillna(0).sum()), 2)
    if extra_labels:
        tot.update(extra_labels)
    return pd.concat([df, pd.DataFrame([tot])], ignore_index=True)


def _render_results(out: ReconciliationOutput, store: ConfigStore) -> None:
    m = out.summary_metrics
    mr = out.match_result
    an = out.analytics
    wf = out.working_file_rows

    pp_cnt = m["phonepe_count"]
    pos_cnt = m["pos_count"]
    pp_tot = m["phonepe_total"]
    pos_tot = m["pos_total"]
    diff_amt = round(pp_tot - pos_tot, 2)

    cnt_status = "OK" if pp_cnt == pos_cnt else "CHECK"
    if abs(diff_amt) < 0.01:
        amt_msg = "OK (Exact Match)"
        amt_cls = "status-pill-ok"
    elif diff_amt > 0:
        amt_msg = f"PhonePe Rs {abs(diff_amt):,.2f} higher"
        amt_cls = "status-pill-warn"
    else:
        amt_msg = f"PhonePe Rs {abs(diff_amt):,.2f} lower"
        amt_cls = "status-pill-warn"

    self_ok = (m["matched_count"] + m["needs_review_count"] + m["phonepe_only_count"]) == pp_cnt

    # Status strip
    s1, s2, s3 = st.columns(3)
    with s1:
        cls = "status-pill-ok" if cnt_status == "OK" else "status-pill-check"
        st.markdown(
            f'<div class="{cls}">Count Check: {cnt_status} (PhonePe {pp_cnt} vs POS {pos_cnt})</div>',
            unsafe_allow_html=True,
        )
    with s2:
        st.markdown(f'<div class="{amt_cls}">Amount Check: {amt_msg}</div>', unsafe_allow_html=True)
    with s3:
        scls = "status-pill-ok" if self_ok else "status-pill-check"
        st.markdown(
            f'<div class="{scls}">Self-Check (Matched+Review+PP-only={pp_cnt}): {"OK" if self_ok else "CHECK"}</div>',
            unsafe_allow_html=True,
        )

    st.write("")

    # KPI Cards
    c1, c2, c3, c4 = st.columns(4)
    c1.metric(
        "📱 PhonePe Total Received",
        f"Rs {pp_tot:,.2f}",
        f"{pp_cnt} txns | UPI Rs {m['phonepe_upi_total']:,.2f} + EGV Rs {m['phonepe_egv_total']:,.2f}",
    )
    c2.metric(
        "🛒 POS Orders Total",
        f"Rs {pos_tot:,.2f}",
        f"{pos_cnt} orders ({m['abandoned_cart_rows_ignored']} cart rows ignored)",
    )
    c3.metric(
        "✅ Matched (Exact + GST)",
        f"{m['matched_count']} Orders | Rs {m['matched_phonepe_total']:,.2f}",
        f"Exact {m['exact_count']} + GST-type {m['gst_count']} | GST Gap Rs {m['gst_gap_total']:,.2f}",
    )
    c4.metric(
        "💰 Final Merged Received",
        f"Rs {m.get('final_received_total', pp_tot):,.2f}",
        f"Potential (incl. POS-only): Rs {m.get('merged_grand_total', pp_tot + m['pos_only_total']):,.2f}",
    )

    st.markdown(
        f'<div class="merged-banner">'
        f'<b>Merged Reconciliation Summary:</b> PhonePe Received = <b>Rs {pp_tot:,.2f}</b> '
        f'(Matched <b>Rs {m["matched_phonepe_total"]:,.2f}</b> + Needs Review <b>Rs {sum(x.phonepe.amount for x in mr.needs_review):,.2f}</b> '
        f'+ PhonePe-only <b>Rs {m["phonepe_only_total"]:,.2f}</b>) '
        f'| Marked Cash/Card/Manual = <b>Rs {m.get("cash_marked_total", 0.0):,.2f}</b> '
        f'| POS-only Pending = <b>Rs {m["pos_only_total"]:,.2f}</b> '
        f'➡️ <b>Working File Received = Rs {m.get("final_received_total", pp_tot):,.2f}</b>'
        f'</div>',
        unsafe_allow_html=True,
    )

    st.download_button(
        label=f"📥 Download Final Reconciliation Excel ({out.excel_filename})",
        data=out.excel_bytes,
        file_name=out.excel_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    # Unknown new products prompt
    if an.unknown_products:
        st.warning(
            f"⚠️ {len(an.unknown_products)} new/unknown product(s) found and placed under the default category. "
            "Assign their categories below:"
        )
        cfg = store.load_config()
        cat_choices = []
        for r in cfg.get("category_rules", []):
            cat = r.get("category", "")
            if cat and cat not in cat_choices:
                cat_choices.append(cat)
        default_cat = cfg.get("default_category", "Other (Laddu/Chakli)")
        if default_cat not in cat_choices:
            cat_choices.append(default_cat)

        with st.form("unknown_products_form"):
            selections: dict[str, str] = {}
            for pname in an.unknown_products:
                col_a, col_b = st.columns([3, 2])
                col_a.write(f"**{pname}**")
                selections[pname] = col_b.selectbox(
                    f"Category for {pname}",
                    options=cat_choices,
                    index=cat_choices.index(default_cat),
                    key=f"unk_{pname}",
                    label_visibility="collapsed",
                )
            if st.form_submit_button("💾 Save Product Categories"):
                overrides = cfg.get("product_category_overrides", {})
                overrides.update(selections)
                cfg["product_category_overrides"] = overrides
                store.save_config(cfg)
                _rebuild_current_output_with_latest_config(store)
                st.success("Categories saved and Excel report updated!")
                st.rerun()

    # Detail Preview Tabs
    t_wf, t_cat, t_mrp, t_match, t_ppo, t_poso, t_rev = st.tabs([
        "📋 Working File (Merged)",
        "📊 Category Sales",
        "🏷️ Actual vs MRP",
        f"✅ Matched ({len(mr.matched)})",
        f"📱 PhonePe-only ({len(mr.phonepe_only)})",
        f"🛒 POS-only ({len(mr.pos_only)})",
        f"🔍 Needs Review ({len(mr.needs_review)})",
    ])

    with t_wf:
        st.caption(
            "Complete merged working file combining POS orders, PhonePe-only (Missed in POS), Needs Review, and marked Cash/Card payments."
        )
        status_opts = ["Show All"] + sorted({r.payment_status for r in wf})
        sel_status = st.selectbox("Filter by Status", options=status_opts, key="wf_filter")
        wf_filtered = wf if sel_status == "Show All" else [r for r in wf if r.payment_status == sel_status]
        df_wf = pd.DataFrame([
            {
                "Status": r.payment_status,
                "Order ID": r.order_id,
                "Customer": r.customer_name,
                "Product Name": r.product_name,
                "Brand / Category": r.category,
                "Qty": r.quantity,
                "POS Order Total": r.pos_order_total,
                "Actual Charged / Product": r.actual_charged_per_product,
                "Amount Received": r.amount_received if r.amount_received is not None else 0.0,
                "PhonePe UTR / Mode": r.utr,
                "Time (IST)": r.time_ist,
            }
            for r in wf_filtered
        ])
        df_wf_tot = _with_total_row(
            df_wf,
            "Status",
            ["Qty", "POS Order Total", "Actual Charged / Product", "Amount Received"],
        )
        st.dataframe(df_wf_tot, use_container_width=True, hide_index=True)

    with t_cat:
        if an.category_summary:
            df_cat = pd.DataFrame([
                {
                    "Category": c.category,
                    "Bill Rows": c.item_count,
                    "Total Qty (Pieces)": c.total_qty,
                    "POS Value (Rs)": c.pos_value_total,
                    "Actual Sale (Rs)": c.actual_sale_total,
                    "MRP Total (Priced)": c.mrp_total,
                    "Discount (Rs)": c.discount_rs_total,
                    "Discount %": f"{(c.discount_pct or 0) * 100:.1f}%",
                    "Missing MRP Rows": c.items_missing_mrp,
                }
                for c in an.category_summary
            ])
            df_cat_tot = _with_total_row(
                df_cat,
                "Category",
                ["Bill Rows", "Total Qty (Pieces)", "POS Value (Rs)", "Actual Sale (Rs)", "MRP Total (Priced)", "Discount (Rs)", "Missing MRP Rows"],
            )
            st.dataframe(df_cat_tot, use_container_width=True, hide_index=True)
            st.info(
                "💡 **Bill Rows vs Total Qty (Pieces):** `'Bill Rows'` = number of bill lines; "
                "`'Total Qty (Pieces)'` = total units sold. For example, 1 Skylish order with 2 packs gives `Bill Rows = 1` and `Total Qty = 2`."
            )

            st.markdown("#### Complete All-Channel Sales Summary (Matched + Review + PhonePe-only + POS-only)")
            nr_pp = round(sum(n.phonepe.amount for n in mr.needs_review), 2)
            df_all_ch = pd.DataFrame([
                {"Bucket": "1. Matched (Category table above)", "Count": m["matched_count"], "PhonePe / Cash Received (Rs)": m["matched_phonepe_total"], "POS Value (Rs)": round(sum(x.pos.total_amount for x in mr.matched), 2)},
                {"Bucket": "2. Needs Review (Amount mismatch)", "Count": m["needs_review_count"], "PhonePe / Cash Received (Rs)": nr_pp, "POS Value (Rs)": round(sum(n.pos.total_amount for n in mr.needs_review), 2)},
                {"Bucket": "3. PhonePe-only (Missed in POS)", "Count": m["phonepe_only_count"], "PhonePe / Cash Received (Rs)": m["phonepe_only_total"], "POS Value (Rs)": 0.0},
                {"Bucket": "4. POS-only (Cash / Card Check)", "Count": m["pos_only_count"], "PhonePe / Cash Received (Rs)": m.get("cash_marked_total", 0.0), "POS Value (Rs)": m["pos_only_total"]},
            ])
            df_all_ch = _with_total_row(df_all_ch, "Bucket", ["Count", "PhonePe / Cash Received (Rs)", "POS Value (Rs)"])
            st.dataframe(df_all_ch, use_container_width=True, hide_index=True)
        else:
            st.info("No category data available.")

    with t_mrp:
        if an.item_rows:
            df_items = pd.DataFrame([
                {
                    "Product": it.product_name,
                    "Variant": it.variant or "-",
                    "Category": it.category,
                    "Qty": it.quantity,
                    "POS Value": it.pos_value,
                    "Actual Sale": it.actual_sale,
                    "Unit MRP": it.mrp_unit,
                    "MRP Total": it.mrp_total,
                    "Discount (Rs)": it.discount_rs,
                }
                for it in an.item_rows
            ])
            df_items_tot = _with_total_row(
                df_items,
                "Product",
                ["Qty", "POS Value", "Actual Sale", "MRP Total", "Discount (Rs)"],
            )
            st.dataframe(df_items_tot, use_container_width=True, hide_index=True)

    with t_match:
        if mr.matched:
            df_m = pd.DataFrame([
                {
                    "PhonePe Time": x.phonepe.txn_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    "UTR": x.phonepe.utr,
                    "PhonePe (Rs)": x.phonepe.amount,
                    "EGV (Rs)": x.phonepe.egv_amount,
                    "Customer": x.pos.customer_name,
                    "Order ID": x.pos.order_id,
                    "POS Time (IST)": x.pos.order_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    "POS (Rs)": x.pos.total_amount,
                    "Gap (s)": x.time_diff_sec,
                    "Type": x.match_type,
                    "Confidence": x.confidence,
                    "Reason": x.reason,
                }
                for x in mr.matched
            ])
            df_m_tot = _with_total_row(df_m, "PhonePe Time", ["PhonePe (Rs)", "EGV (Rs)", "POS (Rs)"])
            st.dataframe(df_m_tot, use_container_width=True, hide_index=True)

    with t_ppo:
        if mr.phonepe_only:
            df_ppo = pd.DataFrame([
                {
                    "Date & Time": p.txn_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    "UTR": p.utr,
                    "PhonePe Total (Rs)": p.amount,
                    "UPI (Rs)": p.upi_amount,
                    "EGV Voucher (Rs)": p.egv_amount,
                    "Terminal": p.terminal_name,
                }
                for p in mr.phonepe_only
            ])
            df_ppo_tot = _with_total_row(df_ppo, "Date & Time", ["PhonePe Total (Rs)", "UPI (Rs)", "EGV Voucher (Rs)"])
            st.dataframe(df_ppo_tot, use_container_width=True, hide_index=True)
            st.caption("Tip: You can assign products and quantities in the '🏷️ PhonePe-only & Cash Tagging' tab (optional).")
        else:
            st.success("No PhonePe-only transactions remaining!")

    with t_poso:
        if mr.pos_only:
            df_poso = pd.DataFrame([
                {
                    "Order ID": o.order_id,
                    "POS Time (IST)": o.order_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    "Customer": o.customer_name,
                    "Status": o.order_status,
                    "POS Total (Rs)": o.total_amount,
                    "POS Net (excl. GST)": round(sum(it.net_amount for it in o.items), 2),
                    "Items": "; ".join(f"{it.product_name} x{it.quantity:g}" for it in o.items),
                }
                for o in mr.pos_only
            ])
            df_poso_tot = _with_total_row(df_poso, "Order ID", ["POS Total (Rs)", "POS Net (excl. GST)"])
            st.dataframe(df_poso_tot, use_container_width=True, hide_index=True)
            st.caption("Tip: Mark Cash/Card payments for these orders in the '🏷️ PhonePe-only & Cash Tagging' tab.")
        else:
            st.success("No POS-only orders remaining!")

    with t_rev:
        if mr.needs_review:
            df_nr = pd.DataFrame([
                {
                    "PhonePe Time": n.phonepe.txn_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    "UTR": n.phonepe.utr,
                    "PhonePe (Rs)": n.phonepe.amount,
                    "Customer": n.pos.customer_name,
                    "Order ID": n.pos.order_id,
                    "POS Time (IST)": n.pos.order_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    "POS (Rs)": n.pos.total_amount,
                    "Diff (Rs)": n.amount_diff,
                    "Gap (s)": n.time_diff_sec,
                    "Reason": n.reason,
                }
                for n in mr.needs_review
            ])
            df_nr_tot = _with_total_row(df_nr, "PhonePe Time", ["PhonePe (Rs)", "POS (Rs)", "Diff (Rs)"])
            st.dataframe(df_nr_tot, use_container_width=True, hide_index=True)
        else:
            st.success("No Needs Review pairs found!")


def _render_upload_tab(store: ConfigStore) -> None:
    cfg = store.load_config()
    st.subheader("Step 1: Upload PhonePe and POS Reports")
    st.caption(
        "Drag and drop one or multiple days of PhonePe (.csv/.xlsx) and HeyHomie POS (.xlsx/.csv) reports together. "
        "Files are automatically detected by column headers (not file names)."
    )

    uploaded = st.file_uploader(
        "Drag and drop files here (select both PhonePe and POS reports)",
        type=["csv", "xlsx", "xlsm"],
        accept_multiple_files=True,
    )

    col_btn1, col_btn2 = st.columns([2, 1])
    with col_btn1:
        run_clicked = st.button("🚀 Reconcile & Generate Excel", type="primary", use_container_width=True)
    with col_btn2:
        inbox_dir = Path(cfg.get("watch_inbox_dir", ""))
        outbox_dir = Path(cfg.get("watch_outbox_dir", ""))
        inbox_count = len(list_inbox_files(inbox_dir))
        watch_clicked = st.button(
            f"📁 Scan Watch Folder ({inbox_count} files)",
            use_container_width=True,
        )

    if run_clicked:
        if not uploaded:
            st.error("Please upload at least one PhonePe report and one POS report first.")
        else:
            file_inputs = [(f.name, f.getvalue()) for f in uploaded]
            try:
                with st.spinner("Reconciling sales and building Excel..."):
                    out = run_reconciliation(file_inputs, store=store, save_to_history=True)
                st.session_state["last_output"] = out
                st.success(f"Done! {out.excel_filename} is ready to download.")
            except FileValidationError as exc:
                st.error(f"❌ File Error: {exc}")
            except Exception as exc:
                st.error(f"❌ Unexpected error: {exc}")

    if watch_clicked:
        ok, msg, out, out_path = scan_and_process_watch_folder(
            inbox_dir, outbox_dir, store=store, archive_processed=True
        )
        if ok and out is not None:
            st.session_state["last_output"] = out
            st.success(f"{msg} (Saved in: {out_path})")
        else:
            st.warning(msg)

    active_out: ReconciliationOutput | None = st.session_state.get("last_output")
    if active_out is not None:
        st.divider()
        _render_results(active_out, store)


def _render_tagging_tab(store: ConfigStore) -> None:
    st.subheader("🏷️ PhonePe-only & Cash/Card Tagging (Optional)")
    st.caption(
        "Tagging is completely optional — you can download the first Excel right away without tagging. "
        "When saved here, PhonePe-only products and POS-only Cash/Card amounts are included in Working File, Category Sales, and Final Totals."
    )

    out: ReconciliationOutput | None = st.session_state.get("last_output")
    if out is None:
        st.info("Please upload and reconcile files in the '📤 Upload & Reconcile' tab first.")
        return

    cfg = store.load_config()
    tags = store.load_tags()
    pos_pay = store.load_pos_payments()
    extra_pay = store.load_extra_payments()

    pp_only = out.match_result.phonepe_only
    pos_only = out.match_result.pos_only

    cat_options = ["(Auto by Name)"]
    for r in cfg.get("category_rules", []):
        c = r.get("category", "")
        if c and c not in cat_options:
            cat_options.append(c)
    default_cat = cfg.get("default_category", "Other (Laddu/Chakli)")
    if default_cat not in cat_options:
        cat_options.append(default_cat)

    # Part A: PhonePe-only Tagging
    st.markdown("### 1. PhonePe-only Transactions (Missing in POS)")
    if not pp_only:
        st.success("No PhonePe-only transactions in this run!")
    else:
        with st.form("phonepe_only_tagging_form"):
            form_inputs: dict[str, dict[str, Any]] = {}
            for idx, pp in enumerate(pp_only, start=1):
                existing = tags.get(pp.txn_key) or tags.get(pp.phonepe_ref_id) or []
                first = existing[0] if existing else {}
                st.markdown(
                    f"**{idx}. {pp.txn_dt.strftime('%d %b %Y, %H:%M:%S')}** | "
                    f"Amount: **Rs {pp.amount:,.2f}** (UPI Rs {pp.upi_amount:,.2f}, EGV Rs {pp.egv_amount:,.2f}) | "
                    f"UTR: `{pp.utr}`"
                )
                c1, c2, c3, c4 = st.columns([3, 1, 1.2, 1.8])
                pname = c1.text_input(
                    "Product Name",
                    value=str(first.get("product_name", "")),
                    placeholder="e.g., TAWA10OP..._Aarogyam or KK_...",
                    key=f"tag_prod_{pp.txn_key}",
                )
                qty = c2.number_input(
                    "Qty",
                    min_value=1.0,
                    step=1.0,
                    value=float(first.get("qty", 1.0)),
                    key=f"tag_qty_{pp.txn_key}",
                )
                price = c3.number_input(
                    "Price/Unit (Rs)",
                    min_value=0.0,
                    step=10.0,
                    value=float(first.get("selling_price", pp.amount)),
                    key=f"tag_price_{pp.txn_key}",
                )
                saved_cat = str(first.get("category", "")) or "(Auto by Name)"
                cat_idx = cat_options.index(saved_cat) if saved_cat in cat_options else 0
                cat = c4.selectbox(
                    "Category",
                    options=cat_options,
                    index=cat_idx,
                    key=f"tag_cat_{pp.txn_key}",
                )
                form_inputs[pp.txn_key] = {
                    "product_name": pname,
                    "qty": qty,
                    "selling_price": price,
                    "category": "" if cat == "(Auto by Name)" else cat,
                }
                st.divider()

            if st.form_submit_button("💾 Save PhonePe-only Tags", type="primary"):
                for tkey, payload in form_inputs.items():
                    if payload["product_name"].strip():
                        store.set_transaction_tags(tkey, [payload])
                    else:
                        store.set_transaction_tags(tkey, [])
                _rebuild_current_output_with_latest_config(store)
                st.success("PhonePe-only tags saved and Excel updated!")
                st.rerun()

    st.divider()

    # Part B: POS-only Cash / Card Payment Marking
    st.markdown("### 2. POS-only Orders (Mark Cash / Card / Other UPI)")
    if not pos_only:
        st.success("No POS-only orders in this run!")
    else:
        with st.form("pos_only_cash_form"):
            pos_inputs: dict[str, dict[str, Any]] = {}
            for idx, o in enumerate(pos_only, start=1):
                saved = pos_pay.get(o.order_id, {})
                net_amt = round(sum(it.net_amount for it in o.items), 2)
                st.markdown(
                    f"**{idx}. {o.customer_name}** (`{o.order_id}`) | "
                    f"POS Total: **Rs {o.total_amount:,.2f}** (Net excl. GST: **Rs {net_amt:,.2f}**)"
                )
                c1, c2 = st.columns([2, 2])
                modes = ["Pending", "CASH", "CARD", "OTHER UPI"]
                cur_mode = str(saved.get("mode") or "Pending")
                m_idx = modes.index(cur_mode) if cur_mode in modes else 0
                sel_mode = c1.selectbox("Payment Mode", options=modes, index=m_idx, key=f"pm_{o.order_id}")
                default_recd = float(saved.get("amount_received", net_amt))
                recd_amt = c2.number_input(
                    "Actual Amount Received (Rs)",
                    min_value=0.0,
                    step=10.0,
                    value=default_recd,
                    key=f"pa_{o.order_id}",
                )
                pos_inputs[o.order_id] = {"mode": sel_mode, "amount_received": float(recd_amt)}
            if st.form_submit_button("💵 Save POS-only Payments", type="primary"):
                cur_all = store.load_pos_payments()
                for oid, val in pos_inputs.items():
                    if val["mode"] == "Pending":
                        cur_all.pop(oid, None)
                    else:
                        cur_all[oid] = val
                store.save_pos_payments(cur_all)
                _rebuild_current_output_with_latest_config(store)
                st.success("POS-only payments saved and Working File + Summary updated!")
                st.rerun()

    st.divider()

    # Part C: Optional Extra Manual Counter Payment
    with st.expander("➕ Extra Cash / Counter Payments (Outside PhonePe & POS)"):
        df_ex = pd.DataFrame(extra_pay) if extra_pay else pd.DataFrame(
            columns=["date", "product_name", "customer_name", "mode", "qty", "amount"]
        )
        edited_ex = st.data_editor(
            df_ex,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            key="extra_pay_editor",
        )
        if st.button("💾 Save Extra Payments"):
            cleaned_ex = []
            for _, row in edited_ex.iterrows():
                amt = row.get("amount")
                if pd.notna(amt) and float(amt) > 0:
                    cleaned_ex.append({
                        "date": str(row.get("date") or ""),
                        "product_name": str(row.get("product_name") or "Manual Counter Sale"),
                        "customer_name": str(row.get("customer_name") or ""),
                        "mode": str(row.get("mode") or "CASH"),
                        "qty": float(row.get("qty") or 1) if pd.notna(row.get("qty")) else 1.0,
                        "amount": float(amt),
                    })
            store.save_extra_payments(cleaned_ex)
            _rebuild_current_output_with_latest_config(store)
            st.success("Extra payments saved and Final Total updated!")
            st.rerun()

    updated_out: ReconciliationOutput = st.session_state["last_output"]
    st.download_button(
        label=f"📥 Download Updated Excel ({updated_out.excel_filename})",
        data=updated_out.excel_bytes,
        file_name=updated_out.excel_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


def _render_history_tab(store: ConfigStore) -> None:
    st.subheader("📜 Run History (Re-download Past Reports)")
    runs = store.load_history()
    if not runs:
        st.info("No reconciliation runs recorded yet.")
        return

    for run in runs:
        s = run.get("summary", {})
        dates = ", ".join(run.get("dates_covered", [])) or "N/A"
        with st.container(border=True):
            c1, c2, c3 = st.columns([3, 3, 2])
            c1.markdown(f"**{run.get('excel_filename')}**")
            c1.caption(f"Run Time: {run.get('created_at')} | Dates: {dates}")
            c2.write(
                f"PhonePe: **{s.get('phonepe_count', 0)}** (Rs {s.get('phonepe_total', 0):,.2f}) | "
                f"POS: **{s.get('pos_count', 0)}** (Rs {s.get('pos_total', 0):,.2f})"
            )
            c2.caption(
                f"Matched: {s.get('matched_count', 0)} | Review: {s.get('needs_review_count', 0)} | "
                f"PP-only: {s.get('phonepe_only_count', 0)} | POS-only: {s.get('pos_only_count', 0)}"
            )
            excel_path = Path(run.get("excel_path", ""))
            if excel_path.exists():
                c3.download_button(
                    "📥 Re-download Excel",
                    data=excel_path.read_bytes(),
                    file_name=run.get("excel_filename", "Reconciliation.xlsx"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"hist_dl_{run.get('run_id')}",
                    use_container_width=True,
                )
            else:
                c3.warning("File missing on disk")


def _render_settings_tab(store: ConfigStore) -> None:
    st.subheader("⚙️ Settings (Time Window, GST %, MRP Master, Category Rules)")
    cfg = store.load_config()
    out: ReconciliationOutput | None = st.session_state.get("last_output")

    with st.expander("⏱️ Matching Time Window & GST %", expanded=True):
        with st.form("matching_settings_form"):
            c1, c2, c3 = st.columns(3)
            m_min = c1.number_input("Match Min Gap (sec)", value=int(cfg["match_min_seconds"]), step=10)
            m_max = c2.number_input("Match Max Gap (sec)", value=int(cfg["match_max_seconds"]), step=30)
            gst_pct = c3.number_input("GST % (POS extra)", value=float(cfg["gst_rate_pct"]), step=0.5)

            c4, c5, c6 = st.columns(3)
            r_min = c4.number_input("Needs Review Min Gap (sec)", value=int(cfg["review_min_seconds"]), step=10)
            r_max = c5.number_input("Needs Review Max Gap (sec)", value=int(cfg["review_max_seconds"]), step=30)
            gst_tol = c6.number_input("GST Rounding Tolerance (Rs)", value=float(cfg["gst_tolerance_rs"]), step=0.01)

            if st.form_submit_button("💾 Save Matching Settings"):
                cfg["match_min_seconds"] = int(m_min)
                cfg["match_max_seconds"] = int(m_max)
                cfg["review_min_seconds"] = int(r_min)
                cfg["review_max_seconds"] = int(r_max)
                cfg["gst_rate_pct"] = float(gst_pct)
                cfg["gst_tolerance_rs"] = float(gst_tol)
                store.save_config(cfg)
                st.success("Matching settings saved!")

    with st.expander("💰 MRP Master (Remembered Across Runs)", expanded=True):
        st.info(
            "Pre-filled KK rules: **Bottle (`_KK`, 75gms) = Rs 135** | **Pouch (`KK_`) = Rs 100** | "
            "Offers: **2 bottles = Rs 250**, **4 bottles = Rs 499**. "
            "Enter Aarogyam or other product MRPs below and click Save:"
        )
        exact_mrp: dict[str, float] = dict(cfg.get("mrp_master", {}).get("exact", {}))
        all_products = set(exact_mrp.keys())
        if out is not None:
            for it in out.analytics.item_rows:
                if it.product_name:
                    all_products.add(it.product_name)

        rows = []
        for pname in sorted(all_products):
            cat, _ = classify_product(pname, cfg)
            rows.append({
                "Product Name": pname,
                "Category": cat,
                "Unit MRP (Rs)": float(exact_mrp[pname]) if pname in exact_mrp else None,
            })

        df_mrp = pd.DataFrame(rows) if rows else pd.DataFrame(columns=["Product Name", "Category", "Unit MRP (Rs)"])
        edited_mrp = st.data_editor(
            df_mrp,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Product Name": st.column_config.TextColumn(required=True),
                "Category": st.column_config.TextColumn(disabled=True),
                "Unit MRP (Rs)": st.column_config.NumberColumn(min_value=0.0, step=1.0),
            },
            key="mrp_editor",
        )
        if st.button("💾 Save MRP Master"):
            new_exact: dict[str, float] = {}
            for _, row in edited_mrp.iterrows():
                pname = str(row.get("Product Name") or "").strip()
                val = row.get("Unit MRP (Rs)")
                if pname and pd.notna(val) and float(val) > 0:
                    new_exact[pname] = float(val)
            cfg.setdefault("mrp_master", {})["exact"] = new_exact
            store.save_config(cfg)
            _rebuild_current_output_with_latest_config(store)
            st.success("MRP Master saved and current report recalculated!")

    with st.expander("🗂️ Category Rules (Editable)"):
        rules = cfg.get("category_rules", [])
        rule_rows = []
        for r in rules:
            rule_rows.append({
                "Category": r.get("category", ""),
                "Match Type": r.get("match_type", "contains"),
                "Pattern": r.get("pattern", ""),
                "Starts With": r.get("starts_with", ""),
                "Ends With": r.get("ends_with", ""),
                "Case Sensitive": bool(r.get("case_sensitive", False)),
            })
        df_rules = pd.DataFrame(rule_rows)
        edited_rules = st.data_editor(
            df_rules,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Match Type": st.column_config.SelectboxColumn(
                    options=["contains", "starts_with", "ends_with", "starts_or_ends", "exact"],
                    required=True,
                ),
            },
            key="rules_editor",
        )
        if st.button("💾 Save Category Rules"):
            updated_rules = []
            for _, row in edited_rules.iterrows():
                cat = str(row.get("Category") or "").strip()
                if not cat:
                    continue
                updated_rules.append({
                    "category": cat,
                    "match_type": str(row.get("Match Type") or "contains"),
                    "pattern": str(row.get("Pattern") or ""),
                    "starts_with": str(row.get("Starts With") or ""),
                    "ends_with": str(row.get("Ends With") or ""),
                    "case_sensitive": bool(row.get("Case Sensitive", False)),
                })
            cfg["category_rules"] = updated_rules
            store.save_config(cfg)
            _rebuild_current_output_with_latest_config(store)
            st.success("Category rules saved!")

    with st.expander("📁 Watch Folder (Automatic Processing)"):
        with st.form("watch_folder_form"):
            w_enabled = st.checkbox("Enable Auto Watch Folder", value=bool(cfg.get("watch_folder_enabled", False)))
            w_in = st.text_input("Inbox Folder (Drop PhonePe & POS files here)", value=str(cfg.get("watch_inbox_dir", "")))
            w_out = st.text_input("Outbox Folder (Generated Excel files saved here)", value=str(cfg.get("watch_outbox_dir", "")))
            if st.form_submit_button("💾 Save Watch Folder Settings"):
                cfg["watch_folder_enabled"] = bool(w_enabled)
                cfg["watch_inbox_dir"] = w_in.strip()
                cfg["watch_outbox_dir"] = w_out.strip()
                store.save_config(cfg)
                svc: WatchFolderService | None = st.session_state.get("watch_service")
                if svc is not None:
                    svc.stop()
                    st.session_state.pop("watch_service", None)
                if w_enabled:
                    new_svc = WatchFolderService(w_in.strip(), w_out.strip(), store=store)
                    new_svc.start()
                    st.session_state["watch_service"] = new_svc
                st.success("Watch Folder settings saved!")


def main() -> None:
    store = _get_store()
    cfg = store.load_config()

    if cfg.get("watch_folder_enabled") and "watch_service" not in st.session_state:
        svc = WatchFolderService(cfg["watch_inbox_dir"], cfg["watch_outbox_dir"], store=store)
        svc.start()
        st.session_state["watch_service"] = svc

    st.markdown(
        """
        <div class="hero-box">
          <h1>🧾 Sales Reconciliation Tool</h1>
          <p>Upload PhonePe & HeyHomie POS reports — get a merged Working File and complete Excel in 1 click</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    tab1, tab2, tab3, tab4 = st.tabs([
        "📤 Upload & Reconcile",
        "🏷️ PhonePe-only & Cash Tagging",
        "📜 Run History",
        "⚙️ Settings",
    ])

    with tab1:
        _render_upload_tab(store)
    with tab2:
        _render_tagging_tab(store)
    with tab3:
        _render_history_tab(store)
    with tab4:
        _render_settings_tab(store)


if __name__ == "__main__":
    main()
