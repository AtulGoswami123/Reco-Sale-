"""Global 1-to-1 matching between PhonePe transactions and HeyHomie POS orders."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from src.parsers import PhonePeTxn, PosOrder


@dataclass
class MatchedPair:
    phonepe: PhonePeTxn
    pos: PosOrder
    match_type: str  # "Exact" or "GST not collected"
    time_diff_sec: float  # pos.order_dt - phonepe.txn_dt
    gst_gap: float  # pos.total_amount - phonepe.amount
    confidence: str
    reason: str


@dataclass
class ReviewPair:
    phonepe: PhonePeTxn
    pos: PosOrder
    time_diff_sec: float
    amount_diff: float
    reason: str


@dataclass
class MatchResult:
    matched: list[MatchedPair] = field(default_factory=list)
    needs_review: list[ReviewPair] = field(default_factory=list)
    phonepe_only: list[PhonePeTxn] = field(default_factory=list)
    pos_only: list[PosOrder] = field(default_factory=list)

    @property
    def exact_count(self) -> int:
        return sum(1 for m in self.matched if m.match_type == "Exact")

    @property
    def gst_count(self) -> int:
        return sum(1 for m in self.matched if m.match_type == "GST not collected")

    @property
    def matched_phonepe_total(self) -> float:
        return round(sum(m.phonepe.amount for m in self.matched), 2)

    @property
    def matched_pos_total(self) -> float:
        return round(sum(m.pos.total_amount for m in self.matched), 2)

    @property
    def gst_gap_total(self) -> float:
        return round(sum(m.gst_gap for m in self.matched), 2)

    @property
    def phonepe_only_total(self) -> float:
        return round(sum(t.amount for t in self.phonepe_only), 2)

    @property
    def pos_only_total(self) -> float:
        return round(sum(o.total_amount for o in self.pos_only), 2)


def _confidence_label(abs_gap_sec: float) -> str:
    if abs_gap_sec <= 60:
        return "High"
    if abs_gap_sec <= 300:
        return "Medium"
    return "Low (Check)"


def reconcile_transactions(
    phonepe_txns: list[PhonePeTxn],
    pos_orders: list[PosOrder],
    *,
    match_min_seconds: float = -60.0,
    match_max_seconds: float = 600.0,
    review_min_seconds: float = -60.0,
    review_max_seconds: float = 300.0,
    gst_rate_pct: float = 5.0,
    exact_tolerance_rs: float = 0.01,
    gst_tolerance_rs: float = 0.06,
) -> MatchResult:
    """Globally match PhonePe transactions to POS orders (1-to-1, smallest time gap first).

    Pass 1 matches pairs within ``[match_min_seconds, match_max_seconds]`` where
    ``pos_time - phonepe_time`` is in window and amount is either Exact or
    ``round(phonepe_amount * (1 + gst_rate_pct/100), 2)`` within ``gst_tolerance_rs``.

    Pass 2 inspects leftover unmatched pairs within ``[review_min_seconds, review_max_seconds]``
    and flags close-in-time / mismatched-amount pairs as ``Needs Review``.
    """
    gst_multiplier = 1.0 + (gst_rate_pct / 100.0)

    # Pass 1: Build ALL candidate pairs and sort globally by smallest abs(time_diff_sec).
    candidates: list[tuple[float, int, float, int, int, str, float]] = []
    for p_idx, pp in enumerate(phonepe_txns):
        expected_with_gst = round(pp.amount * gst_multiplier, 2)
        for o_idx, pos in enumerate(pos_orders):
            time_diff = (pos.order_dt - pp.txn_dt).total_seconds()
            if not (match_min_seconds <= time_diff <= match_max_seconds):
                continue

            exact_diff = abs(pos.total_amount - pp.amount)
            gst_diff = abs(pos.total_amount - expected_with_gst)

            if exact_diff <= exact_tolerance_rs:
                candidates.append((abs(time_diff), 0, exact_diff, p_idx, o_idx, "Exact", time_diff))
            elif gst_diff <= gst_tolerance_rs:
                candidates.append((abs(time_diff), 1, gst_diff, p_idx, o_idx, "GST not collected", time_diff))

    candidates.sort(key=lambda item: (item[0], item[1], item[2], item[3], item[4]))

    used_pp: set[int] = set()
    used_pos: set[int] = set()
    matched: list[MatchedPair] = []

    for abs_gap, _prio, _amt_err, p_idx, o_idx, mtype, raw_diff in candidates:
        if p_idx in used_pp or o_idx in used_pos:
            continue
        used_pp.add(p_idx)
        used_pos.add(o_idx)
        pp = phonepe_txns[p_idx]
        pos = pos_orders[o_idx]
        gst_gap = round(pos.total_amount - pp.amount, 2)
        conf = _confidence_label(abs_gap)
        if mtype == "Exact":
            reason = f"Exact amount match (Rs{pp.amount:,.2f}), time gap {raw_diff:+.0f}s"
        else:
            reason = (
                f"GST not collected ({gst_rate_pct:g}% POS extra): "
                f"PhonePe Rs{pp.amount:,.2f} vs POS Rs{pos.total_amount:,.2f} (gap Rs{gst_gap:,.2f}), "
                f"time gap {raw_diff:+.0f}s"
            )
        matched.append(
            MatchedPair(
                phonepe=pp,
                pos=pos,
                match_type=mtype,
                time_diff_sec=round(raw_diff, 1),
                gst_gap=gst_gap,
                confidence=conf,
                reason=reason,
            )
        )

    # Sort matched rows chronologically by PhonePe transaction time (newest or oldest first — keep PhonePe report order / chronological).
    matched.sort(key=lambda m: m.phonepe.txn_dt, reverse=True)

    # Pass 2: Needs Review on leftovers close in time but different amount.
    review_candidates: list[tuple[float, float, int, int, float]] = []
    for p_idx, pp in enumerate(phonepe_txns):
        if p_idx in used_pp:
            continue
        for o_idx, pos in enumerate(pos_orders):
            if o_idx in used_pos:
                continue
            time_diff = (pos.order_dt - pp.txn_dt).total_seconds()
            if review_min_seconds <= time_diff <= review_max_seconds:
                amt_diff = abs(pos.total_amount - pp.amount)
                review_candidates.append((abs(time_diff), amt_diff, p_idx, o_idx, time_diff))

    review_candidates.sort(key=lambda item: (item[0], item[1], item[2], item[3]))
    needs_review: list[ReviewPair] = []
    for _abs_gap, _amt_diff, p_idx, o_idx, raw_diff in review_candidates:
        if p_idx in used_pp or o_idx in used_pos:
            continue
        used_pp.add(p_idx)
        used_pos.add(o_idx)
        pp = phonepe_txns[p_idx]
        pos = pos_orders[o_idx]
        amt_diff = round(pos.total_amount - pp.amount, 2)
        reason = (
            f"Close in time ({raw_diff:+.0f}s) but amount differs: "
            f"PhonePe Rs{pp.amount:,.2f} vs POS Rs{pos.total_amount:,.2f} (diff Rs{amt_diff:+,.2f})"
        )
        needs_review.append(
            ReviewPair(
                phonepe=pp,
                pos=pos,
                time_diff_sec=round(raw_diff, 1),
                amount_diff=amt_diff,
                reason=reason,
            )
        )

    phonepe_only = [pp for idx, pp in enumerate(phonepe_txns) if idx not in used_pp]
    pos_only = [pos for idx, pos in enumerate(pos_orders) if idx not in used_pos]

    return MatchResult(
        matched=matched,
        needs_review=needs_review,
        phonepe_only=phonepe_only,
        pos_only=pos_only,
    )
