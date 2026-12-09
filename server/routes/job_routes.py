# -*- coding: utf-8 -*-
"""
server.routes.job_routes — Background Job Submission, Status, Cancel & SSE Stream (v6.0).
"""

from __future__ import annotations

import json
import queue
from typing import Any, Dict

from server.jobs.runners import execute_job_action, run_job_action_in_process
from server.schema_validator import validate_endpoint_payload
from .base import read_json_body, router, send_error, send_json


def dispatch_job_submission(
    action: str,
    payload: Dict[str, Any],
    *,
    execution_mode: str = "thread",
) -> str:
    """Submit a studio job to `PersistentJobQueue` in thread or process execution mode."""
    from server.app import global_job_manager

    if execution_mode == "process":
        return global_job_manager.submit_job(
            action,
            payload,
            run_job_action_in_process,
            execution_mode="process",
        )

    def _runner(job_payload: Dict[str, Any], cb: Any) -> Any:
        return execute_job_action(action, job_payload, cb)

    return global_job_manager.submit_job(action, payload, _runner, execution_mode="thread")


def stream_job_sse(handler: Any, job_id: str) -> None:
    """Stream Server-Sent Events (SSE) for background job progress tracking."""
    from server.app import global_job_manager

    job = global_job_manager.get_job(job_id)
    if not job:
        send_json(handler, {"error": f"Job not found: {job_id}"}, status=404)
        return

    handler.send_response(200)
    if hasattr(handler, "_send_cors_headers"):
        handler._send_cors_headers()
    handler.send_header("Content-Type", "text/event-stream; charset=utf-8")
    handler.send_header("Cache-Control", "no-cache, no-transform")
    handler.send_header("Connection", "keep-alive")
    handler.send_header("X-Accel-Buffering", "no")
    handler.end_headers()

    initial_data = f"data: {json.dumps(job, ensure_ascii=False)}\n\n".encode("utf-8")
    try:
        handler.wfile.write(initial_data)
        handler.wfile.flush()
    except Exception:
        return

    if job["status"] in ("completed", "failed", "cancelled"):
        return

    q = global_job_manager.subscribe(job_id)
    if not q:
        return

    try:
        while True:
            try:
                event = q.get(timeout=25)
                data_str = f"data: {json.dumps(event, ensure_ascii=False)}\n\n"
                handler.wfile.write(data_str.encode("utf-8"))
                handler.wfile.flush()
                if event.get("status") in ("completed", "failed", "cancelled"):
                    break
            except queue.Empty:
                handler.wfile.write(b": keep-alive\n\n")
                handler.wfile.flush()
    except (BrokenPipeError, ConnectionResetError, Exception):
        pass
    finally:
        global_job_manager.unsubscribe(job_id, q)


@router.get("/api/jobs")
def handle_jobs_list(handler: Any) -> None:
    from server.app import global_job_manager

    jobs = global_job_manager.list_jobs(limit=50)
    send_json(handler, {"jobs": jobs, "total": len(jobs)})


@router.get("/api/jobs/<job_id>")
@router.get("/api/jobs/<job_id>/status")
def handle_job_detail(handler: Any, job_id: str) -> None:
    from server.app import global_job_manager

    job = global_job_manager.get_job(job_id)
    if not job:
        send_error(handler, f"Job not found: {job_id}", status=404)
        return
    send_json(handler, job)


@router.get("/api/jobs/<job_id>/stream")
def handle_job_stream_route(handler: Any, job_id: str) -> None:
    stream_job_sse(handler, job_id)


@router.post("/api/jobs/submit")
def handle_jobs_submit(handler: Any) -> None:
    payload = read_json_body(handler)
    val_err = validate_endpoint_payload("POST", "/api/jobs/submit", payload)
    if val_err:
        send_error(handler, val_err, status=400)
        return

    action = str(payload.get("action", "convert"))
    job_payload = payload.get("payload", payload)
    execution_mode = str(payload.get("execution_mode", "thread")).lower()

    if hasattr(handler, "_dispatch_job_submission"):
        # Forward execution_mode when supported while remaining compatible with 2-arg test stubs
        import inspect

        dispatch_fn = handler._dispatch_job_submission
        try:
            sig = inspect.signature(dispatch_fn)
            accepts_mode = "execution_mode" in sig.parameters or any(
                p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values()
            )
        except (TypeError, ValueError):
            accepts_mode = False
        if accepts_mode:
            job_id = dispatch_fn(action, job_payload, execution_mode=execution_mode)
        else:
            job_id = dispatch_fn(action, job_payload)
    else:
        job_id = dispatch_job_submission(action, job_payload, execution_mode=execution_mode)

    send_json(
        handler,
        {
            "success": True,
            "job_id": job_id,
            "status": "pending",
            "stream_url": f"/api/jobs/{job_id}/stream",
            "status_url": f"/api/jobs/{job_id}/status",
            "cancel_url": f"/api/jobs/{job_id}/cancel",
        },
    )


@router.post("/api/jobs/<job_id>/cancel")
def handle_job_cancel(handler: Any, job_id: str) -> None:
    from server.app import global_job_manager

    body = read_json_body(handler) if int(handler.headers.get("Content-Length", 0) or 0) > 0 else {}
    reason = str(body.get("reason") or "Người dùng yêu cầu hủy tác vụ.")
    res = global_job_manager.cancel_job(job_id, reason=reason)
    if not res.get("found"):
        send_error(handler, res.get("error", f"Job not found: {job_id}"), status=404)
        return
    send_json(handler, res)
