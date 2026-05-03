from __future__ import annotations

import json
import re
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

from scripts import process_order_fill
from scripts import process_yp_invoice

from .extractors import extract_order_control


ROOT_DIR = Path(__file__).resolve().parents[1]
SCRIPT_DIR = ROOT_DIR / "scripts"
OUTPUT_DIR = ROOT_DIR / "output"
WORK_DIR = ROOT_DIR / "work"
ORDER_CONTROL_DB = OUTPUT_DIR / "order_control.sqlite"
ORDER_CONTROL_RAW_JSONL = WORK_DIR / "order_control_raw_rows.jsonl"
MAINTAINABLE_STATUSES = {"", "待装柜"}


def get_order_control_db_path() -> Path:
    return ORDER_CONTROL_DB


def normalize_maintained_status(status: str | None) -> str | None:
    value = "" if status is None else str(status).strip()
    if value in {"空", "none", "None", "null"}:
        value = ""
    if value not in MAINTAINABLE_STATUSES:
        allowed = "空、待装柜"
        raise ValueError(f"Status must be one of: {allowed}.")
    return value or None


def quote_ident(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'


def database_exists(db_path: Path | None = None) -> bool:
    path = db_path or ORDER_CONTROL_DB
    return path.exists() and path.stat().st_size > 0


def _raw_cell_columns(row: sqlite3.Row) -> list[str]:
    columns = [key for key in row.keys() if re.fullmatch(r"c\d+", key)]
    return sorted(columns, key=lambda name: int(name[1:]))


def load_preserved_order_control_statuses(db_path: Path | None = None, config: dict[str, Any] | None = None) -> dict[str, list[Any]]:
    path = db_path or ORDER_CONTROL_DB
    if not database_exists(path):
        return {}

    config = config or process_order_fill.load_config(SCRIPT_DIR / "config.json")
    status_header = config["source"]["status_header"]
    prefer_last = bool(config["source"].get("prefer_last_duplicate_header", True))

    with connect_order_control(path) as conn:
        status_columns: dict[str, int] = {}
        for row in conn.execute(
            """
            SELECT sheet_name, col_index
            FROM order_control_headers
            WHERE col_name = ?
            ORDER BY sheet_name, col_index
            """,
            (status_header,),
        ):
            sheet_name = row["sheet_name"]
            col_index = int(row["col_index"]) - 1
            if prefer_last or sheet_name not in status_columns:
                status_columns[sheet_name] = col_index

        raw_cell_columns = [
            row["name"]
            for row in conn.execute("PRAGMA table_info(order_control_raw_rows)").fetchall()
            if re.fullmatch(r"c\d+", str(row["name"]))
        ]
        if not raw_cell_columns:
            return {}

        preserved: dict[str, list[Any]] = {}
        query = f"""
            SELECT s.sheet_name, s.source_row, s.current_product_status, {", ".join([f"r.{column}" for column in raw_cell_columns])}
            FROM order_control_status_records AS s
            JOIN order_control_raw_rows AS r
              ON r.sheet_name = s.sheet_name
             AND r.source_row = s.source_row
            ORDER BY s.sheet_name, s.source_row, s.id
        """
        for row in conn.execute(query):
            sheet_name = row["sheet_name"]
            status_idx = status_columns.get(sheet_name)
            cells = [row[column] for column in raw_cell_columns]
            signature = process_order_fill.row_signature(sheet_name, cells, status_idx)
            preserved.setdefault(signature, []).append(row["current_product_status"])

    return preserved


def connect_order_control(db_path: Path | None = None) -> sqlite3.Connection:
    path = db_path or ORDER_CONTROL_DB
    if not database_exists(path):
        raise FileNotFoundError(f"Order control database not found: {path}")
    conn = sqlite3.connect(path, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def get_status_counts(db_path: Path | None = None) -> list[dict[str, Any]]:
    if not database_exists(db_path):
        return []
    with connect_order_control(db_path) as conn:
        rows = conn.execute(
            """
            SELECT COALESCE(current_product_status, '') AS status, COUNT(*) AS row_count
            FROM order_control_status_records
            GROUP BY COALESCE(current_product_status, '')
            ORDER BY status
            """
        ).fetchall()
    return [
        {
            "status": row["status"] or "",
            "label": row["status"] or "空",
            "row_count": row["row_count"],
        }
        for row in rows
    ]


def list_order_control_records(
    *,
    search: str = "",
    status: str = "all",
    limit: int = 100,
    offset: int = 0,
    db_path: Path | None = None,
) -> dict[str, Any]:
    path = db_path or ORDER_CONTROL_DB
    if not database_exists(path):
        return {
            "database": str(path),
            "exists": False,
            "rows": [],
            "total": 0,
            "limit": limit,
            "offset": offset,
            "status_counts": [],
        }

    limit = max(1, min(int(limit or 100), 500))
    offset = max(0, int(offset or 0))
    clauses: list[str] = []
    params: list[Any] = []
    search = (search or "").strip()
    if search:
        like = f"%{search}%"
        clauses.append(
            "(article_number LIKE ? OR article_number_raw LIKE ? OR contract_no LIKE ? OR inbound_no LIKE ?)"
        )
        params.extend([like, like, like, like])

    status = (status or "all").strip()
    if status == "blank":
        clauses.append("(current_product_status IS NULL OR current_product_status = '')")
    elif status != "all":
        maintained = normalize_maintained_status(status)
        clauses.append("current_product_status = ?")
        params.append(maintained)

    where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
    with connect_order_control(path) as conn:
        total = conn.execute(
            f"SELECT COUNT(*) AS count FROM order_control_status_records {where_sql}",
            params,
        ).fetchone()["count"]
        rows = conn.execute(
            f"""
            SELECT
              id,
              sheet_name,
              source_row,
              article_number,
              article_number_raw,
              order_quantity,
              current_product_status,
              contract_no,
              inbound_no,
              packaging
            FROM order_control_status_records
            {where_sql}
            ORDER BY
              CASE WHEN current_product_status = '待装柜' THEN 0 ELSE 1 END,
              article_number,
              source_row
            LIMIT ? OFFSET ?
            """,
            [*params, limit, offset],
        ).fetchall()
        status_counts = get_status_counts(path)

    return {
        "database": str(path),
        "exists": True,
        "rows": [dict(row) for row in rows],
        "total": total,
        "limit": limit,
        "offset": offset,
        "status_counts": status_counts,
    }


def update_order_control_status(record_id: int, status: str | None, db_path: Path | None = None) -> dict[str, Any]:
    path = db_path or ORDER_CONTROL_DB
    maintained_status = normalize_maintained_status(status)
    with connect_order_control(path) as conn:
        row = conn.execute(
            "SELECT id FROM order_control_status_records WHERE id = ?",
            (record_id,),
        ).fetchone()
        if not row:
            raise KeyError(f"Order control row not found: {record_id}")
        conn.execute(
            """
            UPDATE order_control_status_records
            SET current_product_status = ?
            WHERE id = ?
            """,
            (maintained_status, record_id),
        )
        conn.commit()
        updated = conn.execute(
            """
            SELECT
              id,
              sheet_name,
              source_row,
              article_number,
              article_number_raw,
              order_quantity,
              current_product_status,
              contract_no,
              inbound_no,
              packaging
            FROM order_control_status_records
            WHERE id = ?
            """,
            (record_id,),
        ).fetchone()
    return dict(updated)


def import_order_control_file(source_path: Path) -> dict[str, Any]:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    preserved_statuses = load_preserved_order_control_statuses(ORDER_CONTROL_DB)
    extraction = extract_order_control(source_path, ORDER_CONTROL_RAW_JSONL, ROOT_DIR)
    config = process_order_fill.load_config(SCRIPT_DIR / "config.json")
    conn, sheet_summary = process_order_fill.build_database(
        ORDER_CONTROL_RAW_JSONL,
        ORDER_CONTROL_DB,
        config,
        preserved_statuses=preserved_statuses,
    )
    try:
        status_counts = get_status_counts(ORDER_CONTROL_DB)
    finally:
        conn.close()
    summary = {
        "database": str(ORDER_CONTROL_DB),
        "raw_jsonl": str(ORDER_CONTROL_RAW_JSONL),
        "extract": extraction,
        "preserved_status_rows": sum(len(values) for values in preserved_statuses.values()),
        "sheet_summary": [list(item) for item in sheet_summary],
        "status_counts": status_counts,
        "imported_at": datetime.now().isoformat(timespec="seconds"),
    }
    (OUTPUT_DIR / "order_control_import_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return summary


def invoice_records_from_database(conn: sqlite3.Connection, config: dict[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    source_cfg = config["source"]
    status_filter = config["status_filter"]
    unit_price_header = source_cfg["unit_price_header"]
    total_price_header = source_cfg["total_price_header"]

    records: list[dict[str, Any]] = []
    sheet_summary: dict[str, dict[str, Any]] = {}
    status_rows = conn.execute(
        """
        SELECT
          article_number,
          article_number_raw,
          order_quantity,
          table_name,
          sheet_name,
          source_row
        FROM order_control_status_records
        WHERE current_product_status = ?
        ORDER BY article_number, source_row
        """,
        (status_filter,),
    ).fetchall()

    table_columns: dict[str, set[str]] = {}
    for row in status_rows:
        table_name = row["table_name"]
        if table_name not in table_columns:
            table_columns[table_name] = {
                col["name"] for col in conn.execute(f"PRAGMA table_info({quote_ident(table_name)})").fetchall()
            }
        columns = table_columns[table_name]
        unit_price = None
        total_price = None
        if unit_price_header in columns or total_price_header in columns:
            select_parts = ["source_row"]
            if unit_price_header in columns:
                select_parts.append(f"{quote_ident(unit_price_header)} AS unit_price")
            else:
                select_parts.append("NULL AS unit_price")
            if total_price_header in columns:
                select_parts.append(f"{quote_ident(total_price_header)} AS total_price")
            else:
                select_parts.append("NULL AS total_price")
            source = conn.execute(
                f"""
                SELECT {", ".join(select_parts)}
                FROM {quote_ident(table_name)}
                WHERE source_row = ?
                """,
                (row["source_row"],),
            ).fetchone()
            if source:
                unit_price = process_yp_invoice.parse_number(source["unit_price"])
                total_price = process_yp_invoice.parse_number(source["total_price"])

        records.append(
            {
                "article_number": row["article_number"],
                "article_number_raw": row["article_number_raw"],
                "quantity": row["order_quantity"],
                "unit_price": unit_price,
                "total_price": total_price,
                "sheet_name": row["sheet_name"],
                "source_row": row["source_row"],
            }
        )
        summary = sheet_summary.setdefault(
            row["sheet_name"],
            {
                "sheet_name": row["sheet_name"],
                "status": "ok",
                "waiting_rows": 0,
                "source": "sqlite",
            },
        )
        summary["waiting_rows"] += 1

    return records, list(sheet_summary.values())
