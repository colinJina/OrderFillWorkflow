import argparse
import csv
import json
import re
import sqlite3
from collections import defaultdict, deque
from datetime import datetime
from pathlib import Path

import openpyxl


def load_config(path: Path) -> dict:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def _normalize_signature_value(value):
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, datetime):
        return value.isoformat(sep=" ", timespec="seconds")
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return ""
        if re.fullmatch(r"-?\d+", text):
            return int(text)
        if re.fullmatch(r"-?\d+\.\d+", text):
            number = float(text)
            return int(number) if number.is_integer() else round(number, 10)
        return text
    return value


def _trim_empty_tail(cells: list) -> list:
    trimmed = list(cells)
    while trimmed and trimmed[-1] is None:
        trimmed.pop()
    return trimmed


def row_signature(sheet_name: str, cells: list, status_idx: int | None = None) -> str:
    normalized_cells = [
        _normalize_signature_value(cell)
        for idx, cell in enumerate(_trim_empty_tail(list(cells)))
        if status_idx is None or idx != status_idx
    ]
    return json.dumps([sheet_name, normalized_cells], ensure_ascii=False, separators=(",", ":"))


def quote_ident(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'


def clean_sheet_name(name) -> str:
    return str(name).strip("'")


def normalize_table_name(sheet_name: str) -> str:
    base = clean_sheet_name(sheet_name).replace("$", "")
    base = re.sub(r"[^0-9A-Za-z_\u4e00-\u9fff]+", "_", base).strip("_")
    if not base:
        base = "sheet"
    if re.match(r"^\d", base):
        base = "sheet_" + base
    return "sheet_" + base.lower()


def normalize_header(value, col_index: int) -> str:
    text = "" if value is None else str(value).strip()
    text = re.sub(r"\s+", "", text)
    if not text:
        text = f"空列_{col_index:03d}"
    if text == ".":
        text = f"原列_{col_index:03d}"
    if text.lower() == "c":
        text = "货号代码"
    return text


def make_unique_headers(headers):
    seen = {}
    result = []
    for col_index, raw_name, sqlite_col in headers:
        base = normalize_header(raw_name, col_index)
        seen[base] = seen.get(base, 0) + 1
        name = base if seen[base] == 1 else f"{base}_{seen[base]}"
        result.append((col_index, name, sqlite_col))
    return result


def normalize_article(value, mode="last_digit_group") -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    if text.endswith(".0"):
        text = text[:-2]
    if mode == "last_digit_group" and not text.isdigit():
        groups = re.findall(r"\d+", text)
        if groups:
            text = groups[-1]
    text = text.lstrip("0")
    return text or "0"


def parse_number(value):
    if value is None:
        return None
    text = str(value).strip().replace(",", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def clean_number(value):
    if value is None:
        return None
    if isinstance(value, str) and value.strip().startswith("="):
        return None
    return parse_number(value)


def normalize_result(value):
    if value is None:
        return None
    if isinstance(value, (float, int)):
        value = round(float(value), 10)
        if value.is_integer():
            return int(value)
    return value


def safe_divide(numerator, denominator):
    numerator = clean_number(numerator)
    denominator = clean_number(denominator)
    if numerator is None or denominator in (None, 0):
        return None
    return normalize_result(numerator / denominator)


def safe_multiply(left, right):
    left = clean_number(left)
    right = clean_number(right)
    if left is None or right is None:
        return None
    return normalize_result(left * right)


def find_header_row(rows, quantity_header: str):
    for row in rows[:12]:
        cells = [str(x or "").strip() for x in row["cells"]]
        if quantity_header in cells:
            return row
    return None


def choose_col(header_cells, header_name: str, prefer_last=True):
    matches = [idx for idx, value in enumerate(header_cells) if str(value or "").strip() == header_name]
    if not matches:
        return None
    return matches[-1] if prefer_last else matches[0]


def load_raw_jsonl(raw_jsonl: Path):
    by_sheet = defaultdict(list)
    max_cols = 0
    with raw_jsonl.open("r", encoding="utf-8") as f:
        for line in f:
            if not line.strip():
                continue
            record = json.loads(line)
            record["sheet_name"] = clean_sheet_name(record["sheet_name"])
            by_sheet[record["sheet_name"]].append(record)
            max_cols = max(max_cols, len(record["cells"]))
    return by_sheet, max_cols


def build_database(
    raw_jsonl: Path,
    db_path: Path,
    config: dict,
    preserved_statuses: dict[str, list] | None = None,
):
    if db_path.exists():
        db_path.unlink()

    source_cfg = config["source"]
    quantity_header = source_cfg["quantity_header"]
    article_header = source_cfg["article_header"]
    status_header = source_cfg["status_header"]
    prefer_last = bool(source_cfg.get("prefer_last_duplicate_header", True))
    article_extract = source_cfg.get("article_extract", "last_digit_group")

    by_sheet, max_cols = load_raw_jsonl(raw_jsonl)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    preserved_status_queues = {
        signature: deque(statuses)
        for signature, statuses in (preserved_statuses or {}).items()
    }

    raw_cols = [f"c{i:03d} TEXT" for i in range(1, max_cols + 1)]
    conn.execute(
        f"""
        CREATE TABLE order_control_raw_rows (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sheet_name TEXT NOT NULL,
            source_row INTEGER NOT NULL,
            {", ".join(raw_cols)}
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE order_control_headers (
            sheet_name TEXT NOT NULL,
            table_name TEXT NOT NULL,
            header_row INTEGER NOT NULL,
            col_index INTEGER NOT NULL,
            col_name TEXT,
            sqlite_col TEXT NOT NULL,
            named_col TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE order_control_status_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sheet_name TEXT NOT NULL,
            table_name TEXT NOT NULL,
            source_row INTEGER NOT NULL,
            article_number TEXT NOT NULL,
            article_number_raw TEXT,
            order_quantity REAL,
            order_quantity_raw TEXT,
            current_product_status TEXT,
            contract_no TEXT,
            inbound_no TEXT,
            packaging TEXT
        )
        """
    )

    raw_insert_cols = ["sheet_name", "source_row"] + [f"c{i:03d}" for i in range(1, max_cols + 1)]
    raw_sql = (
        f"INSERT INTO order_control_raw_rows ({', '.join(raw_insert_cols)}) "
        f"VALUES ({', '.join(['?'] * len(raw_insert_cols))})"
    )

    summary = []
    for sheet_name, rows in by_sheet.items():
        table_name = normalize_table_name(sheet_name)

        for record in rows:
            cells = record["cells"] + [None] * (max_cols - len(record["cells"]))
            conn.execute(raw_sql, [sheet_name, record["source_row"], *cells])

        header = find_header_row(rows, quantity_header)
        if not header:
            summary.append((sheet_name, table_name, len(rows), 0, "no quantity header"))
            continue

        header_row = header["source_row"]
        header_cells = header["cells"]
        last_header_col = max((i + 1 for i, v in enumerate(header_cells) if v not in (None, "")), default=0)
        headers = [(i, header_cells[i - 1] if i - 1 < len(header_cells) else None, f"c{i:03d}") for i in range(1, last_header_col + 1)]
        named_headers = make_unique_headers(headers)

        conn.execute(f"DROP TABLE IF EXISTS {quote_ident(table_name)}")
        named_cols_sql = ["source_row INTEGER NOT NULL"]
        numeric_names = {
            "采购单价", "外销单价", "采购总价", "外销总价", "开票金额",
            "订单数量", "单箱体积", "总体积", "外箱净重", "外箱毛重",
            "总毛重", "总净重",
        }
        for _, name, _ in named_headers:
            col_type = "REAL" if name in numeric_names else "TEXT"
            named_cols_sql.append(f"{quote_ident(name)} {col_type}")
        conn.execute(
            f"""
            CREATE TABLE {quote_ident(table_name)} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                {", ".join(named_cols_sql)}
            )
            """
        )

        for col_index, name, sqlite_col in named_headers:
            raw_name = header_cells[col_index - 1] if col_index - 1 < len(header_cells) else None
            conn.execute(
                "INSERT INTO order_control_headers VALUES (?, ?, ?, ?, ?, ?, ?)",
                (sheet_name, table_name, header_row, col_index, raw_name, sqlite_col, name),
            )

        select_cols = ", ".join(["source_row"] + [sqlite_col for _, _, sqlite_col in named_headers])
        sheet_rows = conn.execute(
            f"""
            SELECT {select_cols}
            FROM order_control_raw_rows
            WHERE sheet_name = ?
              AND source_row > ?
            ORDER BY source_row
            """,
            (sheet_name, header_row),
        ).fetchall()
        insert_cols = ["source_row"] + [name for _, name, _ in named_headers]
        insert_sql = (
            f"INSERT INTO {quote_ident(table_name)} ({', '.join(quote_ident(c) for c in insert_cols)}) "
            f"VALUES ({', '.join(['?'] * len(insert_cols))})"
        )
        conn.executemany(insert_sql, [tuple(row) for row in sheet_rows])

        article_idx = choose_col(header_cells, article_header, prefer_last)
        qty_idx = choose_col(header_cells, quantity_header, prefer_last)
        status_idx = choose_col(header_cells, status_header, prefer_last)
        contract_idx = choose_col(header_cells, "外销合同号", prefer_last=False)
        inbound_idx = choose_col(header_cells, "进仓编号", prefer_last=False)
        packaging_idx = choose_col(header_cells, "包装方式", prefer_last=False)

        status_record_count = 0
        if article_idx is not None and qty_idx is not None and status_idx is not None:
            for record in rows:
                if record["source_row"] <= header_row:
                    continue
                cells = record["cells"]
                raw_article = cells[article_idx] if article_idx < len(cells) else None
                article = normalize_article(raw_article, article_extract)
                if not article:
                    continue
                qty_raw = cells[qty_idx] if qty_idx < len(cells) else None
                qty = parse_number(qty_raw)
                if qty is None:
                    continue
                status_raw = cells[status_idx] if status_idx < len(cells) else None
                status = str(status_raw).strip() if status_raw is not None and str(status_raw).strip() else None
                signature = row_signature(sheet_name, cells, status_idx)
                preserved_queue = preserved_status_queues.get(signature)
                if preserved_queue is not None and len(preserved_queue) > 0:
                    status = preserved_queue.popleft()

                def cell_at(idx):
                    return cells[idx] if idx is not None and idx < len(cells) else None

                conn.execute(
                    """
                    INSERT INTO order_control_status_records (
                        sheet_name, table_name, source_row, article_number, article_number_raw,
                        order_quantity, order_quantity_raw, current_product_status,
                        contract_no, inbound_no, packaging
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        sheet_name,
                        table_name,
                        record["source_row"],
                        article,
                        raw_article,
                        qty,
                        str(qty_raw),
                        status,
                        cell_at(contract_idx),
                        cell_at(inbound_idx),
                        cell_at(packaging_idx),
                    ),
                )
                status_record_count += 1

        try:
            conn.execute(f"CREATE INDEX idx_{table_name}_source_row ON {quote_ident(table_name)} (source_row)")
        except sqlite3.OperationalError:
            pass
        summary.append((sheet_name, table_name, len(sheet_rows), status_record_count, "ok"))

    conn.execute("CREATE INDEX idx_status_article ON order_control_status_records(article_number)")
    conn.execute("CREATE INDEX idx_status_state ON order_control_status_records(current_product_status)")
    conn.execute("CREATE INDEX idx_status_sheet_row ON order_control_status_records(sheet_name, source_row)")
    conn.commit()
    return conn, summary


def find_header_cell(ws, text: str, max_rows=10):
    for row in ws.iter_rows(min_row=1, max_row=min(max_rows, ws.max_row)):
        for cell in row:
            if str(cell.value or "").strip() == text:
                return cell
    return None


def find_target_col(ws, header_name: str):
    cell = find_header_cell(ws, header_name) if header_name else None
    if cell:
        return cell.column
    return None


def default_calculated_columns() -> dict:
    return {
        "pcs_header": "Pcs",
        "box_count_header": "箱数",
        "net_weight_factor_header": "NW outer carton (kg)",
        "total_net_weight_header": "总净重",
        "gross_weight_header": "GW outer carton (kg)",
        "total_gross_weight_header": "总毛重",
        "volume_header": "Volume outer carton (kg)",
        "total_volume_header": "总体积",
    }


def get_target_layout(ws, config: dict):
    target_cfg = config["target"]
    calc_cfg = {**default_calculated_columns(), **target_cfg.get("calculated_columns", {})}
    layout = {
        "article_col": None,
        "quantity_col": find_target_col(ws, target_cfg["quantity_header"]),
        "pcs_col": find_target_col(ws, calc_cfg["pcs_header"]),
        "box_count_col": find_target_col(ws, calc_cfg["box_count_header"]),
        "net_weight_factor_col": find_target_col(ws, calc_cfg["net_weight_factor_header"]),
        "total_net_weight_col": find_target_col(ws, calc_cfg["total_net_weight_header"]),
        "gross_weight_col": find_target_col(ws, calc_cfg["gross_weight_header"]),
        "total_gross_weight_col": find_target_col(ws, calc_cfg["total_gross_weight_header"]),
        "volume_col": find_target_col(ws, calc_cfg["volume_header"]),
        "total_volume_col": find_target_col(ws, calc_cfg["total_volume_header"]),
    }

    article_cell = find_header_cell(ws, target_cfg["article_header"])
    if not article_cell:
        raise RuntimeError(f"Cannot find target article header: {target_cfg['article_header']}")
    layout["article_col"] = article_cell.column
    return layout, target_cfg, calc_cfg


def validation_record(level, error_type, article_number="", target_row="", source_sheet="", source_row="", message=""):
    return {
        "level": level,
        "error_type": error_type,
        "article_number": article_number,
        "target_row": target_row,
        "source_sheet": source_sheet,
        "source_row": source_row,
        "message": message,
    }


def collect_target_articles(ws, article_col: int, article_extract: str):
    target_rows = []
    by_article = defaultdict(list)
    for row_idx in range(1, ws.max_row + 1):
        raw_article = ws.cell(row_idx, article_col).value
        article = normalize_article(raw_article, article_extract)
        if not article.isdigit():
            continue
        row_info = {
            "target_row": row_idx,
            "article_number": article,
            "article_number_raw": raw_article,
        }
        target_rows.append(row_info)
        by_article[article].append(row_info)
    return target_rows, by_article


def write_validation_report(records, csv_path: Path, json_path: Path):
    fieldnames = ["level", "error_type", "article_number", "target_row", "source_sheet", "source_row", "message"]
    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(records)

    summary = {
        "error_count": sum(1 for x in records if x["level"] == "ERROR"),
        "warning_count": sum(1 for x in records if x["level"] == "WARNING"),
        "records": records,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
    }
    json_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def validate_before_fill(conn, target_xlsx: Path, output_dir: Path, config: dict):
    output_cfg = config["output"]
    csv_path = output_dir / output_cfg.get("validation_csv_name", "校验报告.csv")
    json_path = output_dir / output_cfg.get("validation_json_name", "validation_report.json")
    status_filter = config["status_filter"]
    article_extract = config["source"].get("article_extract", "last_digit_group")

    wb = openpyxl.load_workbook(target_xlsx, data_only=True)
    ws = wb.active
    layout, target_cfg, calc_cfg = get_target_layout(ws, config)
    target_rows, target_by_article = collect_target_articles(ws, layout["article_col"], article_extract)
    target_articles = set(target_by_article)

    records = []
    header_checks = [
        ("quantity_col", target_cfg["quantity_header"], "quantity_header_missing"),
        ("pcs_col", calc_cfg["pcs_header"], "pcs_header_missing"),
        ("box_count_col", calc_cfg["box_count_header"], "box_count_header_missing"),
        ("net_weight_factor_col", calc_cfg["net_weight_factor_header"], "net_weight_factor_header_missing"),
        ("total_net_weight_col", calc_cfg["total_net_weight_header"], "total_net_weight_header_missing"),
        ("gross_weight_col", calc_cfg["gross_weight_header"], "gross_weight_header_missing"),
        ("total_gross_weight_col", calc_cfg["total_gross_weight_header"], "total_gross_weight_header_missing"),
        ("volume_col", calc_cfg["volume_header"], "volume_header_missing"),
        ("total_volume_col", calc_cfg["total_volume_header"], "total_volume_header_missing"),
    ]
    for key, header, error_type in header_checks:
        if not layout[key]:
            records.append(
                validation_record(
                    "WARNING",
                    error_type,
                    message=f"Data form 找不到表头 `{header}`，脚本不会写入或计算该字段。",
                )
            )

    for article, rows in target_by_article.items():
        if len(rows) > 1:
            records.append(
                validation_record(
                    "WARNING",
                    "duplicate_target_article",
                    article,
                    target_row=";".join(str(x["target_row"]) for x in rows),
                    message="Data form 中同一个 article 出现多行，请确认是否符合本次装柜清单。",
                )
            )

    waiting_rows = defaultdict(list)
    for row in conn.execute(
        """
        SELECT article_number, sheet_name, source_row, order_quantity, contract_no, inbound_no
        FROM order_control_status_records
        WHERE current_product_status = ?
        ORDER BY article_number, source_row
        """,
        (status_filter,),
    ):
        waiting_rows[row["article_number"]].append(dict(row))
    waiting_articles = set(waiting_rows)

    for row in target_rows:
        article = row["article_number"]
        if article not in waiting_articles:
            records.append(
                validation_record(
                    "ERROR",
                    "missing_waiting_status",
                    article,
                    target_row=row["target_row"],
                    message=f"Data form 中存在该 article，但 Order control 没有 `{status_filter}` 记录；可能忘记把新产品状态改为 `{status_filter}`。",
                )
            )

        pcs = ws.cell(row["target_row"], layout["pcs_col"]).value if layout["pcs_col"] else None
        if clean_number(pcs) in (None, 0):
            records.append(
                validation_record(
                    "ERROR",
                    "invalid_pcs",
                    article,
                    target_row=row["target_row"],
                    message="Data form 的 Pcs 为空、不是数字或为 0，无法计算箱数。",
                )
            )

        optional_inputs = [
            ("net_weight_factor_col", calc_cfg["net_weight_factor_header"], "missing_net_weight_factor"),
            ("gross_weight_col", calc_cfg["gross_weight_header"], "missing_gross_weight"),
            ("volume_col", calc_cfg["volume_header"], "missing_volume"),
        ]
        for col_key, header, error_type in optional_inputs:
            value = ws.cell(row["target_row"], layout[col_key]).value if layout[col_key] else None
            if clean_number(value) is None:
                records.append(
                    validation_record(
                        "WARNING",
                        error_type,
                        article,
                        target_row=row["target_row"],
                        message=f"Data form 的 `{header}` 为空或不是数字，对应计算结果会留空。",
                    )
                )

    for article, rows in waiting_rows.items():
        if article not in target_articles:
            records.append(
                validation_record(
                    "ERROR",
                    "extra_waiting_status",
                    article,
                    source_sheet=";".join(str(x["sheet_name"]) for x in rows),
                    source_row=";".join(str(x["source_row"]) for x in rows),
                    message=f"Order control 中仍有 `{status_filter}` 记录，但本次 Data form 不包含该 article；可能忘记清空旧的 `{status_filter}` 状态。",
                )
            )
        if len(rows) > 1:
            records.append(
                validation_record(
                    "WARNING",
                    "duplicate_waiting_article",
                    article,
                    source_sheet=";".join(str(x["sheet_name"]) for x in rows),
                    source_row=";".join(str(x["source_row"]) for x in rows),
                    message=f"Order control 中同一个 article 有多条 `{status_filter}` 记录，脚本会汇总数量。",
                )
            )

    summary = write_validation_report(records, csv_path, json_path)
    summary.update({"validation_csv": str(csv_path), "validation_json": str(json_path)})
    return summary


def derive_output_name(target_path: Path, suffix: str) -> str:
    return f"{target_path.stem} - {suffix}{target_path.suffix}"


def save_workbook_with_fallback(wb, output_xlsx: Path) -> Path:
    try:
        wb.save(output_xlsx)
        return output_xlsx
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        fallback = output_xlsx.with_name(f"{output_xlsx.stem} - {timestamp}{output_xlsx.suffix}")
        wb.save(fallback)
        return fallback


def fill_target(conn, target_xlsx: Path, output_xlsx: Path, log_csv: Path, config: dict):
    status_filter = config["status_filter"]
    if_not_found = config.get("if_not_found", 0)
    target_cfg = config["target"]

    waiting = dict(
        conn.execute(
            """
            SELECT article_number, SUM(order_quantity) AS total_qty
            FROM order_control_status_records
            WHERE current_product_status = ?
            GROUP BY article_number
            """,
            (status_filter,),
        ).fetchall()
    )
    source_rows = defaultdict(list)
    for row in conn.execute(
        """
        SELECT article_number, sheet_name, source_row, order_quantity, contract_no, inbound_no
        FROM order_control_status_records
        WHERE current_product_status = ?
        ORDER BY article_number, source_row
        """,
        (status_filter,),
    ):
        source_rows[row["article_number"]].append(dict(row))

    wb = openpyxl.load_workbook(target_xlsx)
    ws = wb.active

    layout, _, _ = get_target_layout(ws, config)
    article_col = layout["article_col"]
    qty_col = layout["quantity_col"]
    pcs_col = layout["pcs_col"]
    box_count_col = layout["box_count_col"]
    net_weight_factor_col = layout["net_weight_factor_col"]
    total_net_weight_col = layout["total_net_weight_col"]
    gross_weight_col = layout["gross_weight_col"]
    total_gross_weight_col = layout["total_gross_weight_col"]
    volume_col = layout["volume_col"]
    total_volume_col = layout["total_volume_col"]

    log_rows = []
    article_extract = config["source"].get("article_extract", "last_digit_group")
    for row_idx in range(1, ws.max_row + 1):
        raw_article = ws.cell(row_idx, article_col).value
        article = normalize_article(raw_article, article_extract)
        if not article.isdigit():
            continue
        matched = source_rows.get(article, [])
        total = waiting.get(article, if_not_found)
        filled_quantity = normalize_result(total)
        if qty_col:
            ws.cell(row_idx, qty_col).value = filled_quantity

        pcs = ws.cell(row_idx, pcs_col).value if pcs_col else None
        box_count = safe_divide(filled_quantity, pcs)
        if box_count_col:
            ws.cell(row_idx, box_count_col).value = box_count

        net_weight_factor = ws.cell(row_idx, net_weight_factor_col).value if net_weight_factor_col else None
        total_net_weight = safe_multiply(net_weight_factor, box_count)
        if total_net_weight_col:
            ws.cell(row_idx, total_net_weight_col).value = total_net_weight

        gross_weight = ws.cell(row_idx, gross_weight_col).value if gross_weight_col else None
        total_gross_weight = safe_multiply(gross_weight, box_count)
        if total_gross_weight_col:
            ws.cell(row_idx, total_gross_weight_col).value = total_gross_weight

        volume = ws.cell(row_idx, volume_col).value if volume_col else None
        total_volume = safe_multiply(volume, box_count)
        if total_volume_col:
            ws.cell(row_idx, total_volume_col).value = total_volume

        log_rows.append(
            {
                "target_row": row_idx,
                "article_number": str(raw_article),
                "normalized_article": article,
                "status_filter": status_filter,
                "filled_quantity": filled_quantity,
                "pcs": pcs,
                "box_count": box_count,
                "net_weight_factor": net_weight_factor,
                "total_net_weight": total_net_weight,
                "gross_weight": gross_weight,
                "total_gross_weight": total_gross_weight,
                "volume": volume,
                "total_volume": total_volume,
                "matched_rows": len(matched),
                "source_sheets": ";".join(str(x["sheet_name"]) for x in matched),
                "source_rows": ";".join(str(x["source_row"]) for x in matched),
                "source_quantities": ";".join(str(int(x["order_quantity"]) if float(x["order_quantity"]).is_integer() else x["order_quantity"]) for x in matched),
                "contracts": ";".join(str(x.get("contract_no") or "") for x in matched),
                "inbound_numbers": ";".join(str(x.get("inbound_no") or "") for x in matched),
            }
        )

    output_xlsx = save_workbook_with_fallback(wb, output_xlsx)
    with log_csv.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(log_rows[0].keys()) if log_rows else ["target_row"])
        writer.writeheader()
        writer.writerows(log_rows)
    return log_rows, output_xlsx


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--raw-jsonl", required=True)
    parser.add_argument("--target-xlsx", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--config", required=True)
    args = parser.parse_args()

    raw_jsonl = Path(args.raw_jsonl)
    target_xlsx = Path(args.target_xlsx)
    output_dir = Path(args.output_dir)
    config = load_config(Path(args.config))

    output_dir.mkdir(parents=True, exist_ok=True)
    db_path = output_dir / config["output"]["database_name"]
    output_xlsx = output_dir / derive_output_name(target_xlsx, config["output"]["xlsx_suffix"])
    log_csv = output_dir / config["output"]["match_log_name"]

    conn, sheet_summary = build_database(raw_jsonl, db_path, config)
    try:
        validation_summary = validate_before_fill(conn, target_xlsx, output_dir, config)
        if validation_summary["error_count"] > 0:
            summary = {
                "database": str(db_path),
                "validation_csv": validation_summary["validation_csv"],
                "validation_json": validation_summary["validation_json"],
                "validation_error_count": validation_summary["error_count"],
                "validation_warning_count": validation_summary["warning_count"],
                "sheet_summary": [tuple(x) for x in sheet_summary],
                "generated_at": datetime.now().isoformat(timespec="seconds"),
            }
            summary_path = output_dir / "run_summary.json"
            summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
            print(json.dumps(summary, ensure_ascii=False, indent=2))
            raise RuntimeError(
                f"Validation failed with {validation_summary['error_count']} error(s). "
                f"Check {validation_summary['validation_csv']}."
            )

        log_rows, output_xlsx = fill_target(conn, target_xlsx, output_xlsx, log_csv, config)
        status_counts = conn.execute(
            """
            SELECT COALESCE(current_product_status, '空') AS status, COUNT(*)
            FROM order_control_status_records
            GROUP BY COALESCE(current_product_status, '空')
            ORDER BY status
            """
        ).fetchall()
        status_summary = conn.execute(
            """
            SELECT article_number, SUM(order_quantity) AS qty, COUNT(*) AS rows
            FROM order_control_status_records
            WHERE current_product_status = ?
            GROUP BY article_number
            ORDER BY article_number
            """,
            (config["status_filter"],),
        ).fetchall()

        summary = {
            "database": str(db_path),
            "output_xlsx": str(output_xlsx),
            "match_log": str(log_csv),
            "validation_csv": validation_summary["validation_csv"],
            "validation_json": validation_summary["validation_json"],
            "validation_error_count": validation_summary["error_count"],
            "validation_warning_count": validation_summary["warning_count"],
            "sheet_summary": [tuple(x) for x in sheet_summary],
            "status_counts": [tuple(x) for x in status_counts],
            "filled_target_rows": len(log_rows),
            "matched_articles": sum(1 for x in log_rows if int(x["matched_rows"]) > 0),
            "zero_or_missing_articles": sum(1 for x in log_rows if int(x["matched_rows"]) == 0),
            "status_summary": [tuple(x) for x in status_summary],
            "generated_at": datetime.now().isoformat(timespec="seconds"),
        }
        summary_path = output_dir / "run_summary.json"
        summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    finally:
        conn.close()


if __name__ == "__main__":
    main()
