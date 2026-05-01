from __future__ import annotations

import json
import re
import shutil
import uuid
from concurrent.futures import ThreadPoolExecutor
from dataclasses import asdict, dataclass, field
from datetime import datetime, timedelta
from pathlib import Path
from threading import Lock
from typing import Any

from fastapi import FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from starlette.background import BackgroundTask

from .order_control_store import (
    database_exists as order_control_database_exists,
    get_order_control_db_path,
    import_order_control_file,
    list_order_control_records,
    update_order_control_status,
)
from .workflows import (
    ROOT_DIR,
    WORKFLOW_LABELS,
    WorkflowFailure,
    WorkflowFiles,
    WorkflowRun,
    remove_job_dir,
    run_selected_workflows,
)


RUNTIME_DIR = ROOT_DIR / ".runtime"
JOBS_DIR = RUNTIME_DIR / "jobs"
FRONTEND_DIST = ROOT_DIR / "frontend" / "dist"
JOB_TTL = timedelta(hours=12)
ALLOWED_WORKFLOWS = set(WORKFLOW_LABELS)

executor = ThreadPoolExecutor(max_workers=2)


@dataclass
class JobRecord:
    id: str
    selected_workflows: list[str]
    status: str = "queued"
    progress: int = 0
    step: str = "Queued"
    summary: dict[str, Any] = field(default_factory=dict)
    error: str | None = None
    created_at: str = field(default_factory=lambda: datetime.now().isoformat(timespec="seconds"))
    updated_at: str = field(default_factory=lambda: datetime.now().isoformat(timespec="seconds"))
    zip_path: str | None = None
    download_name: str | None = None
    job_dir: str | None = None


class OrderControlStatusPayload(BaseModel):
    status: str | None = None


jobs: dict[str, JobRecord] = {}
jobs_lock = Lock()

app = FastAPI(title="Order Fill Workflow API", version="1.0.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://127.0.0.1:5173",
        "http://localhost:5173",
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def parse_workflow_selection(value: str) -> list[str]:
    text = (value or "").strip()
    if not text:
        raise ValueError("Select at least one workflow.")
    if text.startswith("["):
        selected = json.loads(text)
    else:
        selected = [item.strip() for item in text.split(",")]
    if not isinstance(selected, list):
        raise ValueError("Workflow selection must be a list.")
    result: list[str] = []
    for item in selected:
        name = str(item).strip()
        if not name:
            continue
        if name not in ALLOWED_WORKFLOWS:
            raise ValueError(f"Unsupported workflow: {name}")
        if name not in result:
            result.append(name)
    if not result:
        raise ValueError("Select at least one workflow.")
    return result


def validate_requested_files(
    selected: list[str],
    available: dict[str, bool],
    order_control_db_available: bool = False,
) -> list[str]:
    missing: list[str] = []
    needs_order_control = "order_fill" in selected or "yp_invoice" in selected
    needs_data_form = "order_fill" in selected or "yp_invoice" in selected
    if needs_order_control and not available.get("order_control") and not order_control_db_available:
        missing.append("Order control database or Order control.xls")
    if needs_data_form and not available.get("data_form"):
        missing.append("Data form.xlsx")
    if "yp_invoice" in selected and not available.get("invoice_template"):
        missing.append("YP invoice template.xlsx")
    if "yp_packing" in selected:
        if not available.get("packing_template"):
            missing.append("YP packing template.xlsx")
        if "order_fill" not in selected and not available.get("completed_data_form"):
            missing.append("Completed Data form.xlsx")
    return missing


def job_to_response(job: JobRecord) -> dict[str, Any]:
    data = asdict(job)
    data.pop("zip_path", None)
    data.pop("job_dir", None)
    data["download_ready"] = job.status == "succeeded" and bool(job.zip_path)
    return data


def set_job(job_id: str, **updates: Any) -> None:
    with jobs_lock:
        job = jobs[job_id]
        for key, value in updates.items():
            setattr(job, key, value)
        job.updated_at = datetime.now().isoformat(timespec="seconds")


def safe_filename(filename: str | None, fallback: str) -> str:
    name = Path(filename or fallback).name
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    return name or fallback


async def save_upload(upload: UploadFile | None, directory: Path, fallback: str) -> Path | None:
    if upload is None:
        return None
    directory.mkdir(parents=True, exist_ok=True)
    filename = safe_filename(upload.filename, fallback)
    path = directory / filename
    if path.exists():
        path = directory / f"{Path(fallback).stem}-{uuid.uuid4().hex[:8]}{Path(filename).suffix}"
    content = await upload.read()
    path.write_bytes(content)
    return path


def cleanup_expired_jobs() -> None:
    cutoff = datetime.now() - JOB_TTL
    expired: list[str] = []
    with jobs_lock:
        for job_id, job in jobs.items():
            if job.status == "running":
                continue
            updated = datetime.fromisoformat(job.updated_at)
            if updated < cutoff:
                expired.append(job_id)
        expired_jobs = [jobs.pop(job_id, None) for job_id in expired]
    for job in expired_jobs:
        if job and job.job_dir:
            shutil.rmtree(job.job_dir, ignore_errors=True)


def cleanup_downloaded_job(job_id: str) -> None:
    with jobs_lock:
        job = jobs.pop(job_id, None)
    if job and job.job_dir:
        shutil.rmtree(job.job_dir, ignore_errors=True)


def run_job(run: WorkflowRun) -> None:
    def progress(value: int, step: str) -> None:
        set_job(run.job_id, status="running", progress=value, step=step)

    try:
        progress(5, "Starting")
        summary, zip_path = run_selected_workflows(run, progress)
        set_job(
            run.job_id,
            status="succeeded",
            progress=100,
            step="Ready to download",
            summary=summary,
            zip_path=str(zip_path),
            download_name=f"order-fill-{run.job_id}.zip",
        )
    except WorkflowFailure as exc:
        set_job(
            run.job_id,
            status="failed",
            progress=100,
            step="Failed",
            error=str(exc),
            summary=exc.summary,
        )
    except Exception as exc:
        set_job(
            run.job_id,
            status="failed",
            progress=100,
            step="Failed",
            error=str(exc),
        )


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/api/order-control")
def get_order_control_records(
    search: str = "",
    status: str = Query("all", pattern="^(all|blank|待装柜)$"),
    limit: int = Query(100, ge=1, le=500),
    offset: int = Query(0, ge=0),
) -> dict[str, Any]:
    return list_order_control_records(search=search, status=status, limit=limit, offset=offset)


@app.patch("/api/order-control/{record_id}/status")
def patch_order_control_status(record_id: int, payload: OrderControlStatusPayload) -> dict[str, Any]:
    try:
        row = update_order_control_status(record_id, payload.status)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail={"message": str(exc)}) from exc
    except KeyError as exc:
        raise HTTPException(status_code=404, detail={"message": str(exc)}) from exc
    except ValueError as exc:
        raise HTTPException(status_code=400, detail={"message": str(exc)}) from exc
    return {"row": row}


@app.post("/api/order-control/import")
async def import_order_control(order_control_file: UploadFile = File(...)) -> dict[str, Any]:
    import_dir = RUNTIME_DIR / "order-control-imports"
    import_dir.mkdir(parents=True, exist_ok=True)
    upload_path = await save_upload(order_control_file, import_dir, "order-control.xls")
    if not upload_path:
        raise HTTPException(status_code=400, detail={"message": "Order control file is required."})
    try:
        summary = import_order_control_file(upload_path)
    except Exception as exc:
        raise HTTPException(status_code=400, detail={"message": str(exc)}) from exc
    return {"summary": summary}


@app.post("/api/jobs")
async def create_job(
    workflows: str = Form(...),
    order_control_file: UploadFile | None = File(None),
    data_form_file: UploadFile | None = File(None),
    completed_data_form_file: UploadFile | None = File(None),
    invoice_template_file: UploadFile | None = File(None),
    packing_template_file: UploadFile | None = File(None),
) -> dict[str, Any]:
    cleanup_expired_jobs()
    try:
        selected = parse_workflow_selection(workflows)
    except (ValueError, json.JSONDecodeError) as exc:
        raise HTTPException(status_code=400, detail={"message": str(exc)}) from exc

    missing = validate_requested_files(
        selected,
        {
            "order_control": order_control_file is not None,
            "data_form": data_form_file is not None,
            "completed_data_form": completed_data_form_file is not None,
            "invoice_template": invoice_template_file is not None,
            "packing_template": packing_template_file is not None,
        },
        order_control_db_available=order_control_database_exists(get_order_control_db_path()),
    )
    if missing:
        raise HTTPException(
            status_code=400,
            detail={"message": "Missing required files.", "missing": missing},
        )

    job_id = uuid.uuid4().hex[:12]
    job_dir = JOBS_DIR / job_id
    input_dir = job_dir / "input"
    work_dir = job_dir / "work"
    output_dir = job_dir / "output"
    for directory in (input_dir, work_dir, output_dir):
        directory.mkdir(parents=True, exist_ok=True)

    files = WorkflowFiles(
        order_control=await save_upload(order_control_file, input_dir, "order-control.xls"),
        data_form=await save_upload(data_form_file, input_dir, "data-form.xlsx"),
        completed_data_form=await save_upload(
            completed_data_form_file,
            input_dir,
            "completed-data-form.xlsx",
        ),
        invoice_template=await save_upload(invoice_template_file, input_dir, "yp-invoice.xlsx"),
        packing_template=await save_upload(packing_template_file, input_dir, "yp-packing.xlsx"),
    )
    run = WorkflowRun(
        job_id=job_id,
        selected_workflows=selected,
        job_dir=job_dir,
        input_dir=input_dir,
        work_dir=work_dir,
        output_dir=output_dir,
        files=files,
    )
    job = JobRecord(
        id=job_id,
        selected_workflows=selected,
        job_dir=str(job_dir),
    )
    with jobs_lock:
        jobs[job_id] = job
    executor.submit(run_job, run)
    return job_to_response(job)


@app.get("/api/jobs/{job_id}")
def get_job(job_id: str) -> dict[str, Any]:
    cleanup_expired_jobs()
    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail={"message": "Job not found or already cleaned up."})
    return job_to_response(job)


@app.get("/api/jobs/{job_id}/download")
def download_job(job_id: str) -> FileResponse:
    with jobs_lock:
        job = jobs.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail={"message": "Job not found or already cleaned up."})
    if job.status != "succeeded" or not job.zip_path:
        raise HTTPException(status_code=409, detail={"message": "Job result is not ready."})
    zip_path = Path(job.zip_path)
    if not zip_path.exists():
        raise HTTPException(status_code=404, detail={"message": "Result package has already been cleaned up."})
    return FileResponse(
        zip_path,
        media_type="application/zip",
        filename=job.download_name or zip_path.name,
        background=BackgroundTask(cleanup_downloaded_job, job_id),
    )


if FRONTEND_DIST.exists():
    app.mount("/", StaticFiles(directory=FRONTEND_DIST, html=True), name="frontend")
