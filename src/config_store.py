"""Persistent configuration, MRP master, category rules, PhonePe-only tags, and run history."""

from __future__ import annotations

import copy
import json
import uuid
from dataclasses import dataclass, field, asdict
from datetime import datetime
from pathlib import Path
from typing import Any

from src.privacy import sanitize_order_summary
from src.ulid_decoder import IST


DEFAULT_DATA_DIR = Path(__file__).resolve().parent.parent / "data"


def default_config() -> dict[str, Any]:
    """Return default application settings, MRP master, and category rules."""
    return {
        "match_min_seconds": -60,
        "match_max_seconds": 600,
        "review_min_seconds": -60,
        "review_max_seconds": 300,
        "gst_rate_pct": 5.0,
        "exact_tolerance_rs": 0.01,
        "gst_tolerance_rs": 0.06,
        "default_category": "Other (Laddu/Chakli)",
        "category_rules": [
            {
                "category": "Aarogyam",
                "match_type": "contains",
                "pattern": "Aarogyam",
                "case_sensitive": False,
            },
            {
                "category": "KK",
                "match_type": "starts_or_ends",
                "starts_with": "KK_",
                "ends_with": "_KK",
                "case_sensitive": True,
            },
            {
                "category": "KK",
                "match_type": "contains",
                "pattern": "KK PODI",
                "case_sensitive": False,
            },
            {
                "category": "Skylish",
                "match_type": "contains",
                "pattern": "Skylish",
                "case_sensitive": False,
            },
        ],
        "product_category_overrides": {},
        "known_default_keywords": ["laddu", "chakli"],
        "mrp_master": {
            "exact": {},
            "patterns": [
                {
                    "match_type": "ends_with",
                    "pattern": "_KK",
                    "mrp": 135.0,
                    "label": "KK Podi Bottle (75gms)",
                },
                {
                    "match_type": "starts_with",
                    "pattern": "KK_",
                    "mrp": 100.0,
                    "label": "KK Podi Pouch",
                },
                {
                    "match_type": "exact_ci",
                    "pattern": "KK PODI",
                    "mrp": 100.0,
                    "label": "KK Podi (Manual Tag)",
                },
            ],
            "offers": [
                {"name": "KK Podi 2 Bottles Offer", "qty": 2, "offer_price": 250.0, "unit_mrp": 135.0},
                {"name": "KK Podi 4 Bottles Offer", "qty": 4, "offer_price": 499.0, "unit_mrp": 135.0},
            ],
        },
        "watch_folder_enabled": False,
        "watch_inbox_dir": str(DEFAULT_DATA_DIR / "watch_inbox"),
        "watch_outbox_dir": str(DEFAULT_DATA_DIR / "watch_outbox"),
    }


def _deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    merged = copy.deepcopy(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(merged.get(k), dict):
            merged[k] = _deep_merge(merged[k], v)
        else:
            merged[k] = copy.deepcopy(v)
    return merged


class ConfigStore:
    """Manages persistent JSON config, PhonePe-only tags, and run history under ``data_dir``."""

    def __init__(self, data_dir: Path | str | None = None) -> None:
        self.data_dir = Path(data_dir) if data_dir else DEFAULT_DATA_DIR
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.config_path = self.data_dir / "config.json"
        self.tags_path = self.data_dir / "tags.json"
        self.pos_payments_path = self.data_dir / "pos_payments.json"
        self.extra_payments_path = self.data_dir / "extra_payments.json"
        self.history_dir = self.data_dir / "history"
        self.history_dir.mkdir(parents=True, exist_ok=True)
        self.history_index_path = self.history_dir / "runs.json"

    def load_config(self) -> dict[str, Any]:
        defaults = default_config()
        if not self.config_path.exists():
            self.save_config(defaults)
            return defaults
        with self.config_path.open("r", encoding="utf-8") as f:
            raw = json.load(f)
        return _deep_merge(defaults, raw)

    def save_config(self, cfg: dict[str, Any]) -> None:
        self.data_dir.mkdir(parents=True, exist_ok=True)
        with self.config_path.open("w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2, ensure_ascii=False)

    def load_tags(self) -> dict[str, list[dict[str, Any]]]:
        """Load saved PhonePe-only product tags keyed by transaction identifier."""
        if not self.tags_path.exists():
            return {}
        with self.tags_path.open("r", encoding="utf-8") as f:
            return json.load(f)

    def save_tags(self, tags: dict[str, list[dict[str, Any]]]) -> None:
        self.data_dir.mkdir(parents=True, exist_ok=True)
        with self.tags_path.open("w", encoding="utf-8") as f:
            json.dump(tags, f, indent=2, ensure_ascii=False)

    def set_transaction_tags(self, txn_key: str, items: list[dict[str, Any]]) -> None:
        tags = self.load_tags()
        cleaned = [it for it in items if (it.get("product_name") or "").strip()]
        if cleaned:
            tags[txn_key] = cleaned
        else:
            tags.pop(txn_key, None)
        self.save_tags(tags)

    def load_pos_payments(self) -> dict[str, dict[str, Any]]:
        """Load saved payment mode & received amount for POS-only orders keyed by order_id."""
        if not self.pos_payments_path.exists():
            return {}
        with self.pos_payments_path.open("r", encoding="utf-8") as f:
            return json.load(f)

    def save_pos_payments(self, payments: dict[str, dict[str, Any]]) -> None:
        self.data_dir.mkdir(parents=True, exist_ok=True)
        with self.pos_payments_path.open("w", encoding="utf-8") as f:
            json.dump(payments, f, indent=2, ensure_ascii=False)

    def load_extra_payments(self) -> list[dict[str, Any]]:
        """Load optional extra manual cash/card payments outside PhonePe & POS."""
        if not self.extra_payments_path.exists():
            return []
        with self.extra_payments_path.open("r", encoding="utf-8") as f:
            return json.load(f)

    def save_extra_payments(self, rows: list[dict[str, Any]]) -> None:
        self.data_dir.mkdir(parents=True, exist_ok=True)
        with self.extra_payments_path.open("w", encoding="utf-8") as f:
            json.dump(rows, f, indent=2, ensure_ascii=False)

    def load_history(self) -> list[dict[str, Any]]:
        if not self.history_index_path.exists():
            return []
        with self.history_index_path.open("r", encoding="utf-8") as f:
            runs = json.load(f)
        return sorted(runs, key=lambda r: r.get("created_at", ""), reverse=True)

    def save_run(
        self,
        *,
        excel_bytes: bytes,
        excel_filename: str,
        phonepe_filenames: list[str],
        pos_filenames: list[str],
        dates_covered: list[str],
        summary_metrics: dict[str, Any],
        snapshot: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Save generated Excel and privacy-sanitized run summary into run history."""
        run_id = f"{datetime.now(IST).strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}"
        run_dir = self.history_dir / run_id
        run_dir.mkdir(parents=True, exist_ok=True)

        excel_path = run_dir / excel_filename
        excel_path.write_bytes(excel_bytes)

        if snapshot is not None:
            safe_snapshot = sanitize_order_summary(snapshot)
            with (run_dir / "snapshot.json").open("w", encoding="utf-8") as f:
                json.dump(safe_snapshot, f, indent=2, ensure_ascii=False, default=str)

        record = {
            "run_id": run_id,
            "created_at": datetime.now(IST).isoformat(timespec="seconds"),
            "excel_filename": excel_filename,
            "excel_path": str(excel_path),
            "phonepe_files": phonepe_filenames,
            "pos_files": pos_filenames,
            "dates_covered": dates_covered,
            "summary": sanitize_order_summary(summary_metrics),
        }

        runs = self.load_history()
        runs.insert(0, record)
        with self.history_index_path.open("w", encoding="utf-8") as f:
            json.dump(runs, f, indent=2, ensure_ascii=False)
        return record
