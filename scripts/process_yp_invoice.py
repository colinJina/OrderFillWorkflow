import argparse
import copy
import csv
import json
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter


def load_config(path: Path) -> dict:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def clean_sheet_name(name) -> str:
    return str(name).strip("'")


def normalize_header(value, col_index: int) -> str:
    text = "" if value is None else str(value).strip()
    text = re.sub(r"\s+", "", text)
    return text or f"空列_{col_index:03d}"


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
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text.startswith("="):
        return None
    text = text.replace(",", "")
    text = text.replace("$", "").replace("￥", "").replace("¥", "").replace("CNY", "")
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    if not match:
        return None
    try:
        return float(match.group(0))
    except ValueError:
        return None


def normalize_result(value):
    if value is None:
        return None
    value = round(float(value), 10)
    if value.is_integer():
        return int(value)
    return value


def choose_col(header_cells, header_name: str, prefer_last=True):
    matches = [
        idx
        for idx, value in enumerate(header_cells)
        if normalize_header(value, idx + 1) == header_name
    ]
    if not matches:
        return None
    return matches[-1] if prefer_last else matches[0]


def find_header_row(rows, required_headers):
    required = set(required_headers)
    for row in rows[:12]:
        found = {normalize_header(value, idx + 1) for idx, value in enumerate(row["cells"])}
        if required.issubset(found):
            return row
    return None


def load_raw_jsonl(raw_jsonl: Path):
    by_sheet = defaultdict(list)
    with raw_jsonl.open("r", encoding="utf-8") as f:
        for line in f:
            if not line.strip():
                continue
            record = json.loads(line)
            record["sheet_name"] = clean_sheet_name(record["sheet_name"])
            by_sheet[record["sheet_name"]].append(record)
    return by_sheet


def collect_order_records(raw_jsonl: Path, config: dict):
    source_cfg = config["source"]
    status_filter = config["status_filter"]
    prefer_last = bool(source_cfg.get("prefer_last_duplicate_header", True))
    article_extract = source_cfg.get("article_extract", "last_digit_group")

    required_headers = [
        source_cfg["article_header"],
        source_cfg["quantity_header"],
        source_cfg["status_header"],
        source_cfg["unit_price_header"],
        source_cfg["total_price_header"],
    ]

    records = []
    sheet_summary = []
    for sheet_name, rows in load_raw_jsonl(raw_jsonl).items():
        header = find_header_row(rows, required_headers)
        if not header:
            sheet_summary.append(
                {
                    "sheet_name": sheet_name,
                    "status": "skipped",
                    "message": "required headers not found",
                    "waiting_rows": 0,
                }
            )
            continue

        cells = header["cells"]
        header_row = header["source_row"]
        article_idx = choose_col(cells, source_cfg["article_header"], prefer_last)
        qty_idx = choose_col(cells, source_cfg["quantity_header"], prefer_last)
        status_idx = choose_col(cells, source_cfg["status_header"], prefer_last)
        unit_idx = choose_col(cells, source_cfg["unit_price_header"], prefer_last)
        total_idx = choose_col(cells, source_cfg["total_price_header"], prefer_last)

        waiting_count = 0
        for row in rows:
            if row["source_row"] <= header_row:
                continue
            row_cells = row["cells"]

            def cell_at(idx):
                return row_cells[idx] if idx is not None and idx < len(row_cells) else None

            status_raw = cell_at(status_idx)
            status = str(status_raw).strip() if status_raw is not None else ""
            if status != status_filter:
                continue

            article_raw = cell_at(article_idx)
            article = normalize_article(article_raw, article_extract)
            quantity = parse_number(cell_at(qty_idx))
            if not article or quantity is None:
                continue

            unit_price = parse_number(cell_at(unit_idx))
            total_price = parse_number(cell_at(total_idx))
            if total_price is None and unit_price is not None:
                total_price = quantity * unit_price

            records.append(
                {
                    "article_number": article,
                    "article_number_raw": article_raw,
                    "quantity": quantity,
                    "unit_price": unit_price,
                    "total_price": total_price,
                    "sheet_name": sheet_name,
                    "source_row": row["source_row"],
                }
            )
            waiting_count += 1

        sheet_summary.append(
            {
                "sheet_name": sheet_name,
                "status": "ok",
                "header_row": header_row,
                "waiting_rows": waiting_count,
            }
        )

    return records, sheet_summary


def aggregate_records(records):
    grouped = defaultdict(list)
    for record in records:
        grouped[record["article_number"]].append(record)

    result = {}
    for article, rows in grouped.items():
        quantity = sum(row["quantity"] for row in rows)
        total_price_values = [row["total_price"] for row in rows if row["total_price"] is not None]
        total_price = sum(total_price_values) if total_price_values else None
        unit_prices = [
            normalize_result(row["unit_price"])
            for row in rows
            if row["unit_price"] is not None
        ]
        unique_unit_prices = sorted(set(unit_prices))
        if len(unique_unit_prices) == 1:
            unit_price = unique_unit_prices[0]
        elif total_price is not None and quantity:
            unit_price = total_price / quantity
        else:
            unit_price = None

        result[article] = {
            "article_number": article,
            "quantity": normalize_result(quantity),
            "unit_price": normalize_result(unit_price) if unit_price is not None else None,
            "total_price": normalize_result(total_price) if total_price is not None else None,
            "source_rows": rows,
            "unit_price_conflict": len(unique_unit_prices) > 1,
        }
    return result


def find_header_cell(ws, text: str, max_rows=12):
    for row in ws.iter_rows(min_row=1, max_row=min(max_rows, ws.max_row)):
        for cell in row:
            if str(cell.value or "").strip() == text:
                return cell
    return None


def collect_data_form_articles(data_form_xlsx: Path, config: dict):
    article_header = config["data_form"]["article_header"]
    article_extract = config["source"].get("article_extract", "last_digit_group")
    wb = openpyxl.load_workbook(data_form_xlsx, data_only=True)
    ws = wb.active
    header_cell = find_header_cell(ws, article_header)
    if not header_cell:
        raise RuntimeError(f"Cannot find Data form article header: {article_header}")

    articles = []
    seen = set()
    for row_idx in range(header_cell.row + 1, ws.max_row + 1):
        raw_article = ws.cell(row_idx, header_cell.column).value
        article = normalize_article(raw_article, article_extract)
        if not article.isdigit():
            continue
        if article in seen:
            continue
        seen.add(article)
        articles.append(
            {
                "article_number": article,
                "article_number_raw": raw_article,
                "data_form_row": row_idx,
            }
        )
    return articles


def find_total_row(ws, start_row: int, unit_price_col: int, amount_col: int, total_label: str):
    label = str(total_label or "").strip().upper()
    for row_idx in range(start_row, ws.max_row + 1):
        candidates = [
            ws.cell(row_idx, unit_price_col).value,
            ws.cell(row_idx, amount_col).value,
        ]
        if any(str(value or "").strip().upper() == label for value in candidates):
            return row_idx
    return ws.max_row + 1


def copy_template_row_styles(ws, source_row: int, target_row: int):
    for col_idx in range(1, ws.max_column + 1):
        source = ws.cell(source_row, col_idx)
        target = ws.cell(target_row, col_idx)
        if source.has_style:
            target._style = copy.copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.protection:
            target.protection = copy.copy(source.protection)
        if source.alignment:
            target.alignment = copy.copy(source.alignment)
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def add_line_item_merges(ws, row_idx: int):
    merge_specs = [(1, 4), (5, 6), (7, 18), (21, 23), (24, 28)]
    for start_col, end_col in merge_specs:
        coord = (
            f"{get_column_letter(start_col)}{row_idx}:"
            f"{get_column_letter(end_col)}{row_idx}"
        )
        if coord not in [str(rng) for rng in ws.merged_cells.ranges]:
            ws.merge_cells(coord)


def prepare_invoice_rows(ws, articles_count: int, target_cfg: dict):
    start_row = int(target_cfg["start_row"])
    unit_price_col = int(target_cfg["unit_price_col"])
    amount_col = int(target_cfg["amount_col"])
    total_row = find_total_row(
        ws,
        start_row,
        unit_price_col,
        amount_col,
        target_cfg.get("total_label", "TOTAL"),
    )
    available_rows = total_row - start_row
    if articles_count > available_rows:
        extra_rows = articles_count - available_rows
        insert_at = total_row
        template_row = max(start_row, total_row - 2)
        ws.insert_rows(insert_at, extra_rows)
        for row_idx in range(insert_at, insert_at + extra_rows):
            copy_template_row_styles(ws, template_row, row_idx)
            add_line_item_merges(ws, row_idx)
        total_row += extra_rows
    return start_row, total_row


def cell_value(ws, row_idx: int, col_idx: int):
    cell = ws.cell(row_idx, col_idx)
    return None if isinstance(cell, MergedCell) else cell.value


def clear_invoice_area(ws, start_row: int, total_row: int, amount_col: int):
    for row_idx in range(start_row, total_row):
        for col_idx in range(1, amount_col + 1):
            cell = ws.cell(row_idx, col_idx)
            if not isinstance(cell, MergedCell):
                cell.value = None


def collect_existing_descriptions(ws, start_row: int, total_row: int, target_cfg: dict, config: dict):
    article_col = int(target_cfg["article_col"])
    description_col = int(target_cfg["description_col"])
    article_extract = config["source"].get("article_extract", "last_digit_group")
    descriptions = {}
    for row_idx in range(start_row, total_row):
        article = normalize_article(cell_value(ws, row_idx, article_col), article_extract)
        description = cell_value(ws, row_idx, description_col)
        if article.isdigit() and description not in (None, ""):
            descriptions[article] = description
    return descriptions


def save_workbook_with_fallback(wb, output_xlsx: Path) -> Path:
    try:
        wb.save(output_xlsx)
        return output_xlsx
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        fallback = output_xlsx.with_name(f"{output_xlsx.stem} - {timestamp}{output_xlsx.suffix}")
        wb.save(fallback)
        return fallback


def derive_output_name(invoice_path: Path, suffix: str) -> str:
    return f"{invoice_path.stem} - {suffix}{invoice_path.suffix}"


def fill_invoice(invoice_xlsx: Path, data_articles, waiting_by_article, output_xlsx: Path, log_csv: Path, config: dict):
    target_cfg = config["target"]
    wb = openpyxl.load_workbook(invoice_xlsx)
    ws = wb[target_cfg["worksheet"]] if target_cfg.get("worksheet") else wb.active

    start_row, total_row = prepare_invoice_rows(ws, len(data_articles), target_cfg)
    descriptions = collect_existing_descriptions(ws, start_row, total_row, target_cfg, config)
    clear_invoice_area(ws, start_row, total_row, int(target_cfg["amount_col"]))

    article_col = int(target_cfg["article_col"])
    description_col = int(target_cfg["description_col"])
    quantity_col = int(target_cfg["quantity_col"])
    unit_price_col = int(target_cfg["unit_price_col"])
    amount_col = int(target_cfg["amount_col"])
    if_not_found = config.get("if_not_found", 0)

    log_rows = []
    for offset, item in enumerate(data_articles):
        row_idx = start_row + offset
        article = item["article_number"]
        waiting = waiting_by_article.get(article)
        quantity = waiting["quantity"] if waiting else if_not_found
        unit_price = waiting["unit_price"] if waiting else None
        amount = waiting["total_price"] if waiting else None
        if amount is None and unit_price is not None and quantity not in (None, ""):
            amount = normalize_result(float(unit_price) * float(quantity))

        ws.cell(row_idx, article_col).value = item["article_number_raw"]
        ws.cell(row_idx, description_col).value = descriptions.get(article)
        ws.cell(row_idx, quantity_col).value = quantity
        ws.cell(row_idx, unit_price_col).value = unit_price
        ws.cell(row_idx, amount_col).value = amount

        source_rows = waiting["source_rows"] if waiting else []
        log_rows.append(
            {
                "invoice_row": row_idx,
                "data_form_row": item["data_form_row"],
                "article_number": item["article_number_raw"],
                "normalized_article": article,
                "status_filter": config["status_filter"],
                "filled_quantity": quantity,
                "unit_price": unit_price,
                "amount": amount,
                "matched_rows": len(source_rows),
                "source_sheets": ";".join(str(x["sheet_name"]) for x in source_rows),
                "source_rows": ";".join(str(x["source_row"]) for x in source_rows),
                "source_quantities": ";".join(str(normalize_result(x["quantity"])) for x in source_rows),
                "unit_price_conflict": bool(waiting and waiting["unit_price_conflict"]),
            }
        )

    amount_letter = get_column_letter(amount_col)
    ws.cell(total_row, amount_col).value = f"=SUM({amount_letter}{start_row}:{amount_letter}{total_row - 1})"

    output_xlsx = save_workbook_with_fallback(wb, output_xlsx)
    with log_csv.open("w", newline="", encoding="utf-8-sig") as f:
        fieldnames = list(log_rows[0].keys()) if log_rows else ["invoice_row"]
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(log_rows)
    return output_xlsx, log_rows


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--raw-jsonl", required=True)
    parser.add_argument("--data-form-xlsx", required=True)
    parser.add_argument("--invoice-xlsx", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--config", required=True)
    args = parser.parse_args()

    raw_jsonl = Path(args.raw_jsonl)
    data_form_xlsx = Path(args.data_form_xlsx)
    invoice_xlsx = Path(args.invoice_xlsx)
    output_dir = Path(args.output_dir)
    config = load_config(Path(args.config))
    output_cfg = config["output"]

    output_dir.mkdir(parents=True, exist_ok=True)
    output_xlsx = output_dir / derive_output_name(invoice_xlsx, output_cfg["xlsx_suffix"])
    log_csv = output_dir / output_cfg["match_log_name"]
    summary_path = output_dir / output_cfg["summary_name"]

    order_records, sheet_summary = collect_order_records(raw_jsonl, config)
    waiting_by_article = aggregate_records(order_records)
    data_articles = collect_data_form_articles(data_form_xlsx, config)
    output_xlsx, log_rows = fill_invoice(
        invoice_xlsx,
        data_articles,
        waiting_by_article,
        output_xlsx,
        log_csv,
        config,
    )

    summary = {
        "output_xlsx": str(output_xlsx),
        "match_log": str(log_csv),
        "data_form_xlsx": str(data_form_xlsx),
        "invoice_template_xlsx": str(invoice_xlsx),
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
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
