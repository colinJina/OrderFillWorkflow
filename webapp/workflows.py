from __future__ import annotations

import json
import shutil
import sqlite3
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

from scripts import process_order_fill
from scripts import process_yp_invoice
from scripts import process_yp_packing

from .extractors import extract_order_control
from .order_control_store import (
    connect_order_control,
    database_exists,
    get_order_control_db_path,
    invoice_records_from_database,
)


WorkflowProgress = Callable[[int, str], None]

ROOT_DIR = Path(__file__).resolve().parents[1]
SCRIPT_DIR = ROOT_DIR / "scripts"

WORKFLOW_LABELS = {
    "order_fill": "Data form",
    "yp_invoice": "YP invoice",
    "yp_packing": "YP packing",
}


class WorkflowFailure(RuntimeError):
    def __init__(self, message: str, summary: dict[str, Any] | None = None):
        super().__init__(message)
        self.summary = summary or {}


@dataclass(frozen=True)
class WorkflowFiles:
    order_control: Path | None = None
    data_form: Path | None = None
    completed_data_form: Path | None = None
    invoice_template: Path | None = None
    packing_template: Path | None = None


@dataclass(frozen=True)
class WorkflowRun:
    job_id: str
    selected_workflows: list[str]
    job_dir: Path
    input_dir: Path
    work_dir: Path
    output_dir: Path
    files: WorkflowFiles


def _json_ready(value: Any) -> Any:
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, sqlite3.Row):
        return [_json_ready(item) for item in tuple(value)]
    if isinstance(value, tuple):
        return [_json_ready(item) for item in value]
    if isinstance(value, list):
        return [_json_ready(item) for item in value]
    if isinstance(value, dict):
        return {str(key): _json_ready(item) for key, item in value.items()}
    return value


def _load_json(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def _status_counts(conn) -> list[list[Any]]:
    rows = conn.execute(
        """
        SELECT COALESCE(current_product_status, '') AS status, COUNT(*) AS row_count
        FROM order_control_status_records
        GROUP BY COALESCE(current_product_status, '')
        ORDER BY status
        """
    ).fetchall()
    return [_json_ready(row) for row in rows]


def _status_summary(conn, status_filter: str) -> list[list[Any]]:
    rows = conn.execute(
        """
        SELECT article_number, SUM(order_quantity) AS qty, COUNT(*) AS rows
        FROM order_control_status_records
        WHERE current_product_status = ?
        GROUP BY article_number
        ORDER BY article_number
        """,
        (status_filter,),
    ).fetchall()
    return [_json_ready(row) for row in rows]


def _build_database(raw_jsonl: Path, output_dir: Path) -> tuple[Any, dict[str, Any]]:
    config = process_order_fill.load_config(SCRIPT_DIR / "config.json")
    db_path = output_dir / config["output"]["database_name"]
    conn, sheet_summary = process_order_fill.build_database(raw_jsonl, db_path, config)
    return conn, {
        "database": str(db_path),
        "sheet_summary": _json_ready(sheet_summary),
        "config": "config.json",
    }


def _open_maintained_database_snapshot(output_dir: Path) -> tuple[Any, dict[str, Any]]:
    source_db = get_order_control_db_path()
    if not database_exists(source_db):
        raise WorkflowFailure("Order control database is empty. Import Order control first.")
    config = process_order_fill.load_config(SCRIPT_DIR / "config.json")
    db_path = output_dir / config["output"]["database_name"]
    shutil.copy2(source_db, db_path)
    conn = connect_order_control(db_path)
    sheet_summary = conn.execute(
        """
        SELECT sheet_name, table_name, COUNT(*) AS rows, 0 AS status_records, 'sqlite' AS status
        FROM order_control_headers
        GROUP BY sheet_name, table_name
        ORDER BY sheet_name
        """
    ).fetchall()
    return conn, {
        "database": str(db_path),
        "source_database": str(source_db),
        "sheet_summary": _json_ready(sheet_summary),
        "config": "config.json",
    }


def _run_order_fill(conn, data_form: Path, output_dir: Path) -> tuple[dict[str, Any], Path]:
    config = process_order_fill.load_config(SCRIPT_DIR / "config.json")
    output_cfg = config["output"]
    output_xlsx = output_dir / process_order_fill.derive_output_name(
        data_form,
        output_cfg["xlsx_suffix"],
    )
    log_csv = output_dir / output_cfg["match_log_name"]

    validation = process_order_fill.validate_before_fill(conn, data_form, output_dir, config)
    if validation["error_count"] > 0:
        summary = {
            "validation_csv": validation["validation_csv"],
            "validation_json": validation["validation_json"],
            "validation_error_count": validation["error_count"],
            "validation_warning_count": validation["warning_count"],
            "status": "failed_validation",
        }
        (output_dir / "run_summary.json").write_text(
            json.dumps(summary, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        raise WorkflowFailure(
            f"Data form validation failed with {validation['error_count']} error(s).",
            {"order_fill": summary},
        )

    log_rows, output_xlsx = process_order_fill.fill_target(
        conn,
        data_form,
        output_xlsx,
        log_csv,
        config,
    )
    summary = {
        "database": str(output_dir / output_cfg["database_name"]),
        "output_xlsx": str(output_xlsx),
        "match_log": str(log_csv),
        "validation_csv": validation["validation_csv"],
        "validation_json": validation["validation_json"],
        "validation_error_count": validation["error_count"],
        "validation_warning_count": validation["warning_count"],
        "status_counts": _status_counts(conn),
        "filled_target_rows": len(log_rows),
        "matched_articles": sum(1 for row in log_rows if int(row["matched_rows"]) > 0),
        "zero_or_missing_articles": sum(1 for row in log_rows if int(row["matched_rows"]) == 0),
        "status_summary": _status_summary(conn, config["status_filter"]),
        "generated_at": datetime.now().isoformat(timespec="seconds"),
    }
    (output_dir / "run_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return _json_ready(summary), output_xlsx


def _run_invoice(
    raw_jsonl: Path | None,
    conn,
    data_form: Path,
    invoice_template: Path,
    output_dir: Path,
) -> dict[str, Any]:
    config = process_yp_invoice.load_config(SCRIPT_DIR / "config_yp_invoice.json")
    output_cfg = config["output"]
    output_xlsx = output_dir / process_yp_invoice.derive_output_name(
        invoice_template,
        output_cfg["xlsx_suffix"],
    )
    log_csv = output_dir / output_cfg["match_log_name"]
    summary_path = output_dir / output_cfg["summary_name"]

    if raw_jsonl and raw_jsonl.exists():
        order_records, sheet_summary = process_yp_invoice.collect_order_records(raw_jsonl, config)
    else:
        if conn is None:
            raise WorkflowFailure("YP invoice requires Order control records.")
        order_records, sheet_summary = invoice_records_from_database(conn, config)
    waiting_by_article = process_yp_invoice.aggregate_records(order_records)
    data_articles = process_yp_invoice.collect_data_form_articles(data_form, config)
    output_xlsx, log_rows = process_yp_invoice.fill_invoice(
        invoice_template,
        data_articles,
        waiting_by_article,
        output_xlsx,
        log_csv,
        config,
    )
    summary = {
        "output_xlsx": str(output_xlsx),
        "match_log": str(log_csv),
        "data_form_xlsx": str(data_form),
        "invoice_template_xlsx": str(invoice_template),
        "status_filter": config["status_filter"],
        "data_form_articles": len(data_articles),
        "matched_articles": sum(1 for row in log_rows if int(row["matched_rows"]) > 0),
        "zero_or_missing_articles": sum(1 for row in log_rows if int(row["matched_rows"]) == 0),
        "unit_price_conflict_articles": [
            row["normalized_article"] for row in log_rows if row["unit_price_conflict"]
        ],
        "sheet_summary": sheet_summary,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
    }
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return _json_ready(summary)


def _run_packing(data_form: Path, packing_template: Path, output_dir: Path) -> dict[str, Any]:
    config = process_yp_packing.load_config(SCRIPT_DIR / "config_yp_packing.json")
    output_cfg = config["output"]
    output_xlsx = output_dir / process_yp_packing.derive_output_name(
        packing_template,
        output_cfg["xlsx_suffix"],
    )
    log_csv = output_dir / output_cfg["match_log_name"]
    report_md = output_dir / output_cfg["report_name"]
    summary_path = output_dir / output_cfg["summary_name"]

    records, data_by_article, source_issues = process_yp_packing.load_data_form(data_form, config)
    output_xlsx, log_rows, _issues, report_summary = process_yp_packing.fill_packing_list(
        packing_template,
        records,
        data_by_article,
        source_issues,
        output_xlsx,
        log_csv,
        report_md,
        config,
    )
    summary = {
        "output_xlsx": str(output_xlsx),
        "match_log": str(log_csv),
        "report_md": str(report_md),
        "data_form_xlsx": str(data_form),
        "packing_template_xlsx": str(packing_template),
        "data_form_articles": len(records),
        "written_rows": len(log_rows),
        "complete_rows": sum(1 for row in log_rows if row["status"] == "filled"),
        "rows_with_blanks": sum(1 for row in log_rows if row["status"] != "filled"),
        "error_count": report_summary["error_count"],
        "warning_count": report_summary["warning_count"],
        "blank_field_counts": report_summary["blank_field_counts"],
        "generated_at": report_summary["generated_at"],
    }
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return _json_ready(summary)


def package_results(run: WorkflowRun, summary: dict[str, Any]) -> Path:
    readme = run.output_dir / "README.txt"
    readme.write_text(
        "\n".join(
            [
                f"Job: {run.job_id}",
                f"Workflows: {', '.join(run.selected_workflows)}",
                f"Generated: {datetime.now().isoformat(timespec='seconds')}",
                "",
                "This package contains generated Excel files, logs, summaries, and the temporary order_control.sqlite database when Order control was used.",
            ]
        )
        + "\n",
        encoding="utf-8",
    )
    (run.output_dir / "job_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    zip_path = run.job_dir / f"{run.job_id}-results.zip"
    if zip_path.exists():
        zip_path.unlink()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path in sorted(run.output_dir.rglob("*")):
            if path.is_file():
                archive.write(path, path.relative_to(run.output_dir.parent))
        raw_jsonl = run.work_dir / "order_control_raw_rows.jsonl"
        if raw_jsonl.exists():
            archive.write(raw_jsonl, raw_jsonl.relative_to(run.job_dir))
    return zip_path


def remove_job_dir(job_dir: Path) -> None:
    if job_dir.exists():
        shutil.rmtree(job_dir)


def run_selected_workflows(run: WorkflowRun, progress: WorkflowProgress) -> tuple[dict[str, Any], Path]:
    selected = set(run.selected_workflows)
    summary: dict[str, Any] = {
        "job_id": run.job_id,
        "workflows": run.selected_workflows,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
    }
    needs_order_control = bool({"order_fill", "yp_invoice"} & selected)
    conn = None
    data_form_for_packing = run.files.completed_data_form

    try:
        raw_jsonl: Path | None = run.work_dir / "order_control_raw_rows.jsonl"
        if needs_order_control:
            if run.files.order_control:
                progress(12, "Extracting Order control")
                summary["extract"] = extract_order_control(run.files.order_control, raw_jsonl, ROOT_DIR)
                progress(28, "Building temporary SQLite database")
                conn, database_summary = _build_database(raw_jsonl, run.output_dir)
            else:
                progress(20, "Loading maintained Order control database")
                raw_jsonl = None
                conn, database_summary = _open_maintained_database_snapshot(run.output_dir)
            summary["order_control"] = database_summary

        if "order_fill" in selected:
            if not conn or not run.files.data_form:
                raise WorkflowFailure("Data form workflow requires Order control and Data form files.")
            progress(45, "Filling Data form")
            order_fill_summary, data_form_for_packing = _run_order_fill(
                conn,
                run.files.data_form,
                run.output_dir,
            )
            summary["order_fill"] = order_fill_summary

        if "yp_invoice" in selected:
            if not run.files.data_form or not run.files.invoice_template:
                raise WorkflowFailure("YP invoice requires Data form and invoice template files.")
            progress(65, "Generating YP invoice")
            summary["yp_invoice"] = _run_invoice(
                raw_jsonl,
                conn,
                run.files.data_form,
                run.files.invoice_template,
                run.output_dir,
            )

        if "yp_packing" in selected:
            if not data_form_for_packing or not run.files.packing_template:
                raise WorkflowFailure("YP packing requires a completed Data form and packing template.")
            progress(82, "Generating YP packing list")
            summary["yp_packing"] = _run_packing(
                data_form_for_packing,
                run.files.packing_template,
                run.output_dir,
            )

        progress(94, "Packaging results")
        zip_path = package_results(run, _json_ready(summary))
        return _json_ready(summary), zip_path
    except WorkflowFailure:
        raise
    except Exception as exc:
        raise WorkflowFailure(str(exc), _json_ready(summary)) from exc
    finally:
        if conn is not None:
            conn.close()
