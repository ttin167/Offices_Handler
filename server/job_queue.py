# -*- coding: utf-8 -*-
"""
server.job_queue — Persistent SQLite Task Queue, Cooperative Cancel & ProcessPool Engine (v6.0).

Conforms to Antigravity v6.0 Enterprise Architecture:
- Guard G1: `PRAGMA journal_mode = WAL; PRAGMA busy_timeout = 5000;`
- Exponential backoff retry on database locks
- Automatic Crash Recovery Sweeper (`recover_stale_jobs`) on server startup
- Cooperative Cancellation (`cancel_job`) + cross-process SQLite flag (`is_job_cancelled`)
- Dual execution backends: `execution_mode="thread"` (default) and `execution_mode="process"` (`ProcessPoolExecutor`)
"""

from __future__ import annotations

import concurrent.futures
import json
import os
import queue
import sqlite3
import threading
import time
import uuid
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Optional, Tuple


@dataclass
class JobRecord:
    job_id: str
    action: str
    status: str  # pending, running, completed, failed, cancelled
    progress: float = 0.0
    message: str = ""
    payload: Dict[str, Any] = field(default_factory=dict)
    result: Optional[Any] = None
    error: Optional[str] = None
    created_at: float = field(default_factory=time.time)
    updated_at: float = field(default_factory=time.time)


def is_job_cancelled(db_path: str, job_id: str) -> bool:
    """
    Process-safe SQLite WAL cancellation check (avoids pickling `threading.Event`
    across `ProcessPoolExecutor` boundaries).
    """
    if not db_path or not job_id or not os.path.isfile(db_path):
        return False
    try:
        with sqlite3.connect(db_path, timeout=2.0) as conn:
            row = conn.execute(
                "SELECT status FROM system_job_queue WHERE job_id = ?", (job_id,)
            ).fetchone()
            return bool(row and row[0] == "cancelled")
    except sqlite3.Error:
        return False


class PersistentJobQueue:
    """Manages asynchronous background jobs with persistent SQLite WAL backing."""

    _instance: Optional[PersistentJobQueue] = None

    def __init__(self, db_path: Optional[str] = None, max_workers: Optional[int] = None) -> None:
        if db_path is None:
            try:
                from server.db import get_db_path

                db_path = get_db_path()
            except Exception:
                db_path = os.path.abspath(os.path.join(os.getcwd(), "history.db"))
        self.db_path = db_path

        if max_workers is None:
            try:
                max_workers = max(1, int(os.environ.get("MAX_JOB_WORKERS", 4)))
            except (ValueError, TypeError):
                max_workers = 4

        self._max_workers = max_workers
        self._executor = concurrent.futures.ThreadPoolExecutor(
            max_workers=max_workers,
            thread_name_prefix="PersistentJobWorker",
        )
        self._process_executor: Optional[concurrent.futures.ProcessPoolExecutor] = None
        self._futures: Dict[str, concurrent.futures.Future[Any]] = {}
        self._lock = threading.Lock()
        self._subscribers: Dict[str, List[queue.Queue]] = {}

        self._init_database()
        self.recover_stale_jobs()

    def _get_process_executor(self) -> concurrent.futures.ProcessPoolExecutor:
        if self._process_executor is None:
            with self._lock:
                if self._process_executor is None:
                    proc_workers = max(1, min(self._max_workers, 2))
                    self._process_executor = concurrent.futures.ProcessPoolExecutor(
                        max_workers=proc_workers
                    )
        return self._process_executor

    @classmethod
    def get_instance(cls, db_path: Optional[str] = None) -> PersistentJobQueue:
        if cls._instance is None:
            cls._instance = PersistentJobQueue(db_path=db_path)
        return cls._instance

    @classmethod
    def reset(cls) -> None:
        if cls._instance is not None:
            cls._instance.close()
            cls._instance = None

    def shutdown(self, wait: bool = True) -> None:
        """Compatibility alias for JobManager.shutdown()."""
        self.close()

    def close(self) -> None:
        """Shut down thread & process executors and checkpoint WAL database cleanly."""
        try:
            self._executor.shutdown(wait=False)
        except Exception:
            pass
        if self._process_executor is not None:
            try:
                self._process_executor.shutdown(wait=False, cancel_futures=True)
            except Exception:
                pass
            self._process_executor = None
        try:
            with sqlite3.connect(self.db_path, timeout=5.0) as conn:
                conn.execute("PRAGMA wal_checkpoint(TRUNCATE);")
        except Exception:
            pass

    def _get_connection(self) -> sqlite3.Connection:
        """Create SQLite connection with Guard G1 (`WAL` + `busy_timeout`)."""
        conn = sqlite3.connect(self.db_path, timeout=10.0)
        conn.execute("PRAGMA journal_mode = WAL;")
        conn.execute("PRAGMA busy_timeout = 5000;")
        conn.row_factory = sqlite3.Row
        return conn

    def _execute_with_retry(self, query: str, params: Tuple[Any, ...] = (), max_retries: int = 5) -> Any:
        """Execute SQL write query with exponential backoff retry on database locks."""
        delay = 0.05
        for attempt in range(max_retries):
            try:
                with self._get_connection() as conn:
                    cursor = conn.cursor()
                    cursor.execute(query, params)
                    conn.commit()
                    return cursor
            except sqlite3.OperationalError as e:
                if "locked" in str(e).lower() and attempt < max_retries - 1:
                    time.sleep(delay)
                    delay *= 2
                else:
                    raise

    def _init_database(self) -> None:
        """Create table and indices if they do not exist."""
        os.makedirs(os.path.dirname(os.path.abspath(self.db_path)), exist_ok=True)
        with self._get_connection() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS system_job_queue (
                    job_id TEXT PRIMARY KEY,
                    action TEXT NOT NULL,
                    status TEXT NOT NULL,
                    progress REAL NOT NULL DEFAULT 0.0,
                    message TEXT,
                    payload_json TEXT,
                    result_json TEXT,
                    error_msg TEXT,
                    created_at REAL NOT NULL,
                    updated_at REAL NOT NULL
                );
                """
            )
            conn.execute(
                """
                CREATE INDEX IF NOT EXISTS idx_job_queue_status
                ON system_job_queue(status);
                """
            )
            conn.commit()

    def recover_stale_jobs(self) -> int:
        """Recover jobs interrupted when server crashed or restarted."""
        now = time.time()
        msg = "Tác vụ bị gián đoạn do máy chủ khởi động lại (Crash Recovery). Đã tự động thu hồi."
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                UPDATE system_job_queue
                SET status = 'failed',
                    message = ?,
                    error_msg = 'SERVER_RESTARTED',
                    updated_at = ?
                WHERE status IN ('running', 'pending');
                """,
                (msg, now),
            )
            conn.commit()
            return cursor.rowcount

    def submit_job(
        self,
        action: str,
        payload: Dict[str, Any],
        runner_fn: Optional[Callable[..., Any]] = None,
        *,
        execution_mode: str = "thread",
        process_args: Optional[Tuple[Any, ...]] = None,
    ) -> str:
        """
        Schedule a persistent background job (`execution_mode='thread'|'process'`)
        and return unique `job_id`.
        """
        job_id = f"job_{int(time.time())}_{uuid.uuid4().hex[:8]}"
        now = time.time()
        initial_msg = "Tác vụ đã được lưu vào hàng đợi CSDL bền bỉ..."

        query = """
            INSERT INTO system_job_queue
            (job_id, action, status, progress, message, payload_json, created_at, updated_at)
            VALUES (?, ?, 'pending', 0.0, ?, ?, ?, ?);
        """
        self._execute_with_retry(
            query,
            (job_id, action, initial_msg, json.dumps(payload, ensure_ascii=False), now, now),
        )

        with self._lock:
            self._subscribers[job_id] = []

        if execution_mode == "process" and runner_fn is not None:
            resolved_args = process_args if process_args is not None else (action, payload, self.db_path, job_id)
            self._submit_process_job(job_id, runner_fn, resolved_args)
            return job_id

        if runner_fn is not None:
            def _worker() -> None:
                if is_job_cancelled(self.db_path, job_id):
                    return
                self.update_progress(job_id, 5.0, "Bắt đầu thực thi tác vụ nền...", status="running")

                def _progress_cb(pct: float, msg: str) -> None:
                    if is_job_cancelled(self.db_path, job_id):
                        raise RuntimeError("JOB_CANCELLED")
                    self.update_progress(job_id, pct, msg)

                try:
                    res = runner_fn(payload, _progress_cb)
                    if is_job_cancelled(self.db_path, job_id):
                        return
                    self.update_progress(
                        job_id,
                        100.0,
                        "Tác vụ hoàn tất thành công!",
                        status="completed",
                        result=res,
                    )
                except Exception as exc:
                    if is_job_cancelled(self.db_path, job_id) or "JOB_CANCELLED" in str(exc):
                        self.update_progress(
                            job_id,
                            100.0,
                            "Tác vụ đã bị hủy theo yêu cầu.",
                            status="cancelled",
                            error="JOB_CANCELLED",
                        )
                        return
                    self.update_progress(
                        job_id,
                        100.0,
                        f"Lỗi tác vụ: {exc}",
                        status="failed",
                        error=str(exc),
                    )
                finally:
                    with self._lock:
                        self._futures.pop(job_id, None)

            fut = self._executor.submit(_worker)
            with self._lock:
                self._futures[job_id] = fut

        return job_id

    def _submit_process_job(
        self,
        job_id: str,
        picklable_fn: Callable[..., Any],
        args: Tuple[Any, ...],
    ) -> None:
        """Dispatch a top-level picklable function onto `ProcessPoolExecutor` with WAL progress relay."""
        self.update_progress(job_id, 5.0, "Đang khởi chạy tiến trình xử lý cô lập...", status="running")
        pool = self._get_process_executor()
        proc_future = pool.submit(picklable_fn, *args)
        with self._lock:
            self._futures[job_id] = proc_future

        def _watch_process_future() -> None:
            last_seen_progress = -1.0
            try:
                while not proc_future.done():
                    time.sleep(0.15)
                    job_snap = self.get_job(job_id)
                    if job_snap and job_snap.get("progress", 0.0) != last_seen_progress:
                        last_seen_progress = float(job_snap.get("progress", 0.0))
                        self._broadcast(job_id, job_snap)

                if is_job_cancelled(self.db_path, job_id):
                    self.update_progress(
                        job_id,
                        100.0,
                        "Tác vụ tiến trình đã bị hủy.",
                        status="cancelled",
                        error="JOB_CANCELLED",
                    )
                    return

                res = proc_future.result()
                self.update_progress(
                    job_id,
                    100.0,
                    "Hoàn tất xử lý trên tiến trình riêng!",
                    status="completed",
                    result=res,
                )
            except Exception as exc:
                if is_job_cancelled(self.db_path, job_id) or "cancel" in str(exc).lower():
                    self.update_progress(
                        job_id,
                        100.0,
                        "Tác vụ tiến trình đã bị hủy.",
                        status="cancelled",
                        error="JOB_CANCELLED",
                    )
                else:
                    self.update_progress(
                        job_id,
                        100.0,
                        f"Lỗi tiến trình xử lý: {exc}",
                        status="failed",
                        error=str(exc),
                    )
            finally:
                with self._lock:
                    self._futures.pop(job_id, None)

        watcher = threading.Thread(target=_watch_process_future, name=f"ProcWatch-{job_id[-8:]}", daemon=True)
        watcher.start()

    def cancel_job(self, job_id: str, reason: str = "Người dùng yêu cầu hủy tác vụ.") -> Dict[str, Any]:
        """Cooperatively cancel a queued or running job (thread-safe & process-safe)."""
        job = self.get_job(job_id)
        if not job:
            return {"success": False, "found": False, "error": f"Job not found: {job_id}"}

        if job["status"] in ("completed", "failed", "cancelled"):
            return {
                "success": True,
                "found": True,
                "job_id": job_id,
                "status": job["status"],
                "already_finished": True,
            }

        with self._lock:
            fut = self._futures.get(job_id)
        if fut is not None:
            fut.cancel()

        self.update_progress(
            job_id,
            float(job.get("progress", 0.0)),
            reason,
            status="cancelled",
            error="JOB_CANCELLED",
        )
        return {
            "success": True,
            "found": True,
            "job_id": job_id,
            "status": "cancelled",
            "message": reason,
        }

    def _broadcast(self, job_id: str, job_data: Dict[str, Any]) -> None:
        with self._lock:
            subscribers = list(self._subscribers.get(job_id, []))
        for q in subscribers:
            try:
                q.put_nowait(job_data)
            except queue.Full:
                pass

    def update_progress(
        self,
        job_id: str,
        progress: float,
        message: str,
        status: Optional[str] = None,
        result: Optional[Any] = None,
        error: Optional[str] = None,
    ) -> None:
        """Update job progress in SQLite and broadcast SSE event."""
        now = time.time()
        pct = round(float(progress), 1)

        # Prevent stale worker heartbeats from overwriting a terminal 'cancelled' status
        if status != "cancelled" and is_job_cancelled(self.db_path, job_id):
            return

        set_clauses = ["progress = ?", "message = ?", "updated_at = ?"]
        params: List[Any] = [pct, message, now]

        if status is not None:
            set_clauses.append("status = ?")
            params.append(status)
        if result is not None:
            set_clauses.append("result_json = ?")
            params.append(json.dumps(result, ensure_ascii=False))
        if error is not None:
            set_clauses.append("error_msg = ?")
            params.append(error)

        params.append(job_id)
        query = f"UPDATE system_job_queue SET {', '.join(set_clauses)} WHERE job_id = ?"
        self._execute_with_retry(query, tuple(params))

        job_data = self.get_job(job_id)
        if job_data:
            self._broadcast(job_id, job_data)

    def get_job(self, job_id: str) -> Optional[Dict[str, Any]]:
        """Retrieve job record from SQLite."""
        with self._get_connection() as conn:
            row = conn.execute(
                "SELECT * FROM system_job_queue WHERE job_id = ?", (job_id,)
            ).fetchone()
            if not row:
                return None
            res_val = json.loads(row["result_json"]) if row["result_json"] else None
            payload_val = json.loads(row["payload_json"]) if row["payload_json"] else {}
            return {
                "job_id": row["job_id"],
                "action": row["action"],
                "status": row["status"],
                "progress": row["progress"],
                "message": row["message"],
                "payload": payload_val,
                "result": res_val,
                "error": row["error_msg"],
                "created_at": row["created_at"],
                "updated_at": row["updated_at"],
            }

    def list_jobs(self, limit: int = 50, status: Optional[str] = None) -> List[Dict[str, Any]]:
        """List recent jobs with optional status filter."""
        with self._get_connection() as conn:
            if status:
                rows = conn.execute(
                    "SELECT * FROM system_job_queue WHERE status = ? ORDER BY created_at DESC LIMIT ?",
                    (status, limit),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM system_job_queue ORDER BY created_at DESC LIMIT ?",
                    (limit,),
                ).fetchall()

            return [
                {
                    "job_id": r["job_id"],
                    "action": r["action"],
                    "status": r["status"],
                    "progress": r["progress"],
                    "message": r["message"],
                    "error": r["error_msg"],
                    "created_at": r["created_at"],
                    "updated_at": r["updated_at"],
                }
                for r in rows
            ]

    def subscribe(self, job_id: str) -> queue.Queue:
        """Subscribe to live SSE events for a specific job."""
        q: queue.Queue = queue.Queue(maxsize=100)
        with self._lock:
            if job_id not in self._subscribers:
                self._subscribers[job_id] = []
            self._subscribers[job_id].append(q)

        current = self.get_job(job_id)
        if current:
            try:
                q.put_nowait(current)
            except queue.Full:
                pass
        return q

    def unsubscribe(self, job_id: str, q: queue.Queue) -> None:
        """Remove a subscriber queue."""
        with self._lock:
            if job_id in self._subscribers:
                try:
                    self._subscribers[job_id].remove(q)
                except ValueError:
                    pass
