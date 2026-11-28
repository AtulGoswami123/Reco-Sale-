"""Watch-folder scanner & background monitor for automated reconciliation."""

from __future__ import annotations

import shutil
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Callable

from watchdog.events import FileSystemEventHandler
from watchdog.observers import Observer

from src.config_store import ConfigStore
from src.parsers import FileValidationError
from src.pipeline import ReconciliationOutput, run_reconciliation
from src.privacy import get_logger
from src.ulid_decoder import IST

logger = get_logger(__name__)

SUPPORTED_EXTS = {".csv", ".xlsx", ".xlsm"}


def list_inbox_files(inbox_dir: Path) -> list[Path]:
    """Return sorted non-temporary report files sitting in ``inbox_dir``."""
    if not inbox_dir.exists():
        return []
    files = [
        p
        for p in sorted(inbox_dir.iterdir())
        if p.is_file()
        and p.suffix.lower() in SUPPORTED_EXTS
        and not p.name.startswith("~$")
        and not p.name.startswith(".")
    ]
    return files


def scan_and_process_watch_folder(
    inbox_dir: Path | str,
    outbox_dir: Path | str,
    *,
    store: ConfigStore | None = None,
    archive_processed: bool = True,
) -> tuple[bool, str, ReconciliationOutput | None, Path | None]:
    """Scan ``inbox_dir``, reconcile if both PhonePe and POS files are present, and save to ``outbox_dir``."""
    inbox = Path(inbox_dir)
    outbox = Path(outbox_dir)
    inbox.mkdir(parents=True, exist_ok=True)
    outbox.mkdir(parents=True, exist_ok=True)

    files = list_inbox_files(inbox)
    if not files:
        return False, "Watch folder is empty — no new CSV/XLSX files found.", None, None

    cfg_store = store or ConfigStore()
    try:
        out = run_reconciliation(files, store=cfg_store, save_to_history=True)
    except FileValidationError as exc:
        return False, str(exc), None, None

    target_path = outbox / out.excel_filename
    if target_path.exists():
        stamp = datetime.now(IST).strftime("%Y%m%d_%H%M%S")
        target_path = outbox / f"{target_path.stem}_{stamp}{target_path.suffix}"
    target_path.write_bytes(out.excel_bytes)

    if archive_processed:
        run_id = (out.history_record or {}).get("run_id") or datetime.now(IST).strftime("%Y%m%d_%H%M%S")
        proc_dir = inbox / "processed" / run_id
        proc_dir.mkdir(parents=True, exist_ok=True)
        for src_file in files:
            shutil.move(str(src_file), str(proc_dir / src_file.name))

    msg = (
        f"Auto-reconcile complete! Processed {len(files)} file(s) -> "
        f"{target_path.name} ({out.summary_metrics['matched_count']} matched)."
    )
    logger.info(msg)
    return True, msg, out, target_path


class _InboxHandler(FileSystemEventHandler):
    def __init__(self, on_change: Callable[[], None]) -> None:
        super().__init__()
        self._on_change = on_change

    def on_created(self, event):  # type: ignore[override]
        if not event.is_directory:
            self._on_change()

    def on_moved(self, event):  # type: ignore[override]
        if not event.is_directory:
            self._on_change()


class WatchFolderService:
    """Optional background watchdog observer with debounced folder processing."""

    def __init__(
        self,
        inbox_dir: Path | str,
        outbox_dir: Path | str,
        *,
        store: ConfigStore | None = None,
        debounce_sec: float = 1.5,
    ) -> None:
        self.inbox_dir = Path(inbox_dir)
        self.outbox_dir = Path(outbox_dir)
        self.store = store or ConfigStore()
        self.debounce_sec = debounce_sec
        self._observer: Observer | None = None
        self._lock = threading.Lock()
        self._timer: threading.Timer | None = None
        self.last_status: str = "Stopped"
        self.last_output_path: Path | None = None

    def _schedule_scan(self) -> None:
        with self._lock:
            if self._timer is not None:
                self._timer.cancel()
            self._timer = threading.Timer(self.debounce_sec, self._run_once)
            self._timer.daemon = True
            self._timer.start()

    def _run_once(self) -> None:
        # Small delay in case Windows is still flushing Excel copy
        time.sleep(0.3)
        ok, msg, _out, out_path = scan_and_process_watch_folder(
            self.inbox_dir, self.outbox_dir, store=self.store, archive_processed=True
        )
        self.last_status = msg
        if ok and out_path is not None:
            self.last_output_path = out_path

    def start(self) -> None:
        if self._observer is not None:
            return
        self.inbox_dir.mkdir(parents=True, exist_ok=True)
        self.outbox_dir.mkdir(parents=True, exist_ok=True)
        observer = Observer()
        observer.schedule(_InboxHandler(self._schedule_scan), str(self.inbox_dir), recursive=False)
        observer.start()
        self._observer = observer
        self.last_status = f"Running — watching folder: {self.inbox_dir}"

    def stop(self) -> None:
        with self._lock:
            if self._timer is not None:
                self._timer.cancel()
                self._timer = None
        if self._observer is not None:
            self._observer.stop()
            self._observer.join(timeout=3.0)
            self._observer = None
        self.last_status = "Stopped"
