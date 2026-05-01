import argparse
import copy
import csv
import json
import re
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter


FIELD_LABELS = {
    "quantity": "QUANTITY,PCS / 数量",
    "pcs_per_ctn": "PCS/CTN / Pcs",
    "total_ctn": "TOTAL,CTN / 箱数",
    "nw_outer": "N.W. (KGS) / NW outer carton (kg)",
    "gw_outer": "G.W. (KGS) / GW outer carton (kg)",
    "total_nw": "N.W.KGS / 总净重",
    "total_gw": "G.W.KGS / 总毛重",
    "cbm": "CBM / 总体积",
}


def load_config(path: Path) -> dict:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def normalize_text(value) -> str:
    return re.sub(r"\s+", "", str(value or "").strip())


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
    text = text.replace(",", "").replace("$", "").replace("￥", "").replace("¥", "")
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


def find_header_cell(ws, text: str, max_rows=12):
    target = normalize_text(text)
    for row in ws.iter_rows(min_row=1, max_row=min(max_rows, ws.max_row)):
        for cell in row:
            if normalize_text(cell.value) == target:
                return cell
    return None


def load_data_form(data_form_xlsx: Path, config: dict):
    data_cfg = config["data_form"]
    header_names = data_cfg["headers"]
    article_extract = data_cfg.get("article_extract", "last_digit_group")

    wb = openpyxl.load_workbook(data_form_xlsx, data_only=True)
    ws = wb.active

    header_cells = {"article": find_header_cell(ws, data_cfg["article_header"])}
    for field, header in header_names.items():
        header_cells[field] = find_header_cell(ws, header)

    header_issues = []
    for key, cell in header_cells.items():
        header = data_cfg["article_header"] if key == "article" else header_names[key]
        if not cell:
            header_issues.append(
                {
                    "level": "ERROR",
                    "type": "missing_header",
                    "article": "",
                    "source_row": "",
                    "field": key,
                    "message": f"Data form 找不到表头 `{header}`，对应字段不会填入。",
                }
            )

    article_cell = header_cells["article"]
    if not article_cell:
        return [], {}, header_issues

    start_row = article_cell.row + 1
    rows = []
    by_article = defaultdict(list)
    for row_idx in range(start_row, ws.max_row + 1):
        raw_article = ws.cell(row_idx, article_cell.column).value
        article = normalize_article(raw_article, article_extract)
        if not article.isdigit():
            continue

        values = {}
        field_issues = []
        for field, cell in header_cells.items():
            if field == "article":
                continue
            if not cell:
                values[field] = None
                continue
            raw_value = ws.cell(row_idx, cell.column).value
            parsed = parse_number(raw_value)
            values[field] = normalize_result(parsed) if parsed is not None else None
            if parsed is None:
                field_issues.append(field)

        record = {
            "article": article,
            "raw_article": raw_article,
            "source_row": row_idx,
            "values": values,
            "field_issues": field_issues,
        }
        rows.append(record)
        by_article[article].append(record)

    issues = header_issues[:]
    for article, article_rows in by_article.items():
        if len(article_rows) > 1:
            issues.append(
                {
                    "level": "ERROR",
                    "type": "duplicate_source_article",
                    "article": article,
                    "source_row": ";".join(str(x["source_row"]) for x in article_rows),
                    "field": "",
                    "message": "Data form 中同一个 Article number 出现多行，为避免随意选择，本 article 所有目标字段留空。",
                }
            )
        else:
            row = article_rows[0]
            for field in row["field_issues"]:
                issues.append(
                    {
                        "level": "WARNING",
                        "type": "missing_or_invalid_value",
                        "article": article,
                        "source_row": row["source_row"],
                        "field": field,
                        "message": f"Data form 字段 `{FIELD_LABELS[field]}` 为空或不是数字，目标对应单元格留空。",
                    }
                )

    unique_records = {}
    for article, article_rows in by_article.items():
        unique_records[article] = article_rows[0] if len(article_rows) == 1 else None

    return rows, unique_records, issues


def cell_value(ws, row_idx: int, col_idx: int):
    cell = ws.cell(row_idx, col_idx)
    return None if isinstance(cell, MergedCell) else cell.value


def set_cell_value(ws, row_idx: int, col_idx: int, value):
    cell = ws.cell(row_idx, col_idx)
    if not isinstance(cell, MergedCell):
        cell.value = value
        return
    for merged_range in ws.merged_cells.ranges:
        if cell.coordinate in merged_range:
            ws.cell(merged_range.min_row, merged_range.min_col).value = value
            return
    raise RuntimeError(f"Cannot write merged cell {cell.coordinate}: parent merge range not found.")


def find_label_row(ws, start_row: int, label: str, max_scan_rows=None):
    target = normalize_text(label).upper()
    max_row = max_scan_rows or ws.max_row
    for row_idx in range(start_row, max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            if normalize_text(cell_value(ws, row_idx, col_idx)).upper() == target:
                return row_idx
    return None


def copy_template_row_styles(ws, source_row: int, target_row: int):
    for col_idx in range(1, ws.max_column + 1):
        source = ws.cell(source_row, col_idx)
        target = ws.cell(target_row, col_idx)
        if source.has_style:
            target._style = copy.copy(source._style)
        target.number_format = source.number_format
        target.protection = copy.copy(source.protection)
        target.alignment = copy.copy(source.alignment)
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def add_detail_merges(ws, row_idx: int):
    merge_specs = [
        (1, 2),
        (3, 14),
        (15, 17),
        (18, 19),
        (20, 21),
        (22, 24),
        (25, 27),
        (28, 30),
        (31, 33),
        (34, 36),
    ]
    existing = {str(rng) for rng in ws.merged_cells.ranges}
    for start_col, end_col in merge_specs:
        coord = (
            f"{get_column_letter(start_col)}{row_idx}:"
            f"{get_column_letter(end_col)}{row_idx}"
        )
        if coord not in existing:
            ws.merge_cells(coord)


def prepare_target_rows(ws, item_count: int, target_cfg: dict):
    start_row = int(target_cfg["start_row"])
    total_by_container_row = find_label_row(
        ws,
        start_row,
        target_cfg.get("total_by_container_label", "TOTALBYCONTAINER:"),
    )
    if not total_by_container_row:
        raise RuntimeError("Cannot find TOTAL BY CONTAINER row in packing list.")

    available_rows = total_by_container_row - start_row
    if item_count > available_rows:
        extra_rows = item_count - available_rows
        insert_at = total_by_container_row
        template_row = max(start_row, total_by_container_row - 1)
        ws.insert_rows(insert_at, extra_rows)
        for row_idx in range(insert_at, insert_at + extra_rows):
            copy_template_row_styles(ws, template_row, row_idx)
            add_detail_merges(ws, row_idx)
        total_by_container_row += extra_rows

    total_row = find_label_row(
        ws,
        total_by_container_row + 1,
        target_cfg.get("total_label", "TOTAL:"),
    )
    if not total_row:
        total_row = total_by_container_row + 1
    return start_row, total_by_container_row, total_row


def collect_existing_target_items(ws, start_row: int, total_by_container_row: int, target_cfg: dict, config: dict):
    article_col = int(target_cfg["article_col"])
    description_col = int(target_cfg.get("description_col") or 0)
    article_extract = config["data_form"].get("article_extract", "last_digit_group")
    items = []
    descriptions = {}
    for row_idx in range(start_row, total_by_container_row):
        raw_article = cell_value(ws, row_idx, article_col)
        article = normalize_article(raw_article, article_extract)
        if not article.isdigit():
            continue
        description = cell_value(ws, row_idx, description_col) if description_col else None
        if description not in (None, ""):
            descriptions[article] = description
        items.append({"article": article, "raw_article": raw_article, "target_row": row_idx})
    return items, descriptions


def clear_target_area(ws, start_row: int, total_by_container_row: int, max_col: int):
    for row_idx in range(start_row, total_by_container_row):
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row_idx, col_idx)
            if not isinstance(cell, MergedCell):
                cell.value = None


def save_workbook_with_fallback(wb, output_xlsx: Path) -> Path:
    try:
        wb.save(output_xlsx)
        return output_xlsx
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        fallback = output_xlsx.with_name(f"{output_xlsx.stem} - {timestamp}{output_xlsx.suffix}")
        wb.save(fallback)
        return fallback


def derive_output_name(packing_path: Path, suffix: str) -> str:
    return f"{packing_path.stem} - {suffix}{packing_path.suffix}"


def write_totals(ws, start_row: int, last_item_row: int, total_by_container_row: int, total_row: int, target_cfg: dict):
    sum_fields = [
        "quantity_col",
        "total_ctn_col",
        "total_nw_col",
        "total_gw_col",
        "cbm_col",
    ]
    for key in sum_fields:
        col = int(target_cfg[key])
        letter = get_column_letter(col)
        formula = f"=SUM({letter}{start_row}:{letter}{last_item_row})" if last_item_row >= start_row else "=0"
        set_cell_value(ws, total_by_container_row, col, formula)
        set_cell_value(ws, total_row, col, f"={letter}{total_by_container_row}")


def fill_packing_list(packing_xlsx: Path, records_in_order, data_by_article, source_issues, output_xlsx: Path, log_csv: Path, report_md: Path, config: dict):
    target_cfg = config["target"]
    wb = openpyxl.load_workbook(packing_xlsx)
    ws = wb[target_cfg["worksheet"]] if target_cfg.get("worksheet") else wb.active

    provisional_count = max(1, len(records_in_order))
    start_row, total_by_container_row, total_row = prepare_target_rows(ws, provisional_count, target_cfg)
    existing_items, descriptions = collect_existing_target_items(ws, start_row, total_by_container_row, target_cfg, config)

    if existing_items:
        line_items = existing_items
        source_articles = {record["article"] for record in records_in_order}
        target_articles = {item["article"] for item in existing_items}
        source_only = sorted(source_articles - target_articles)
        target_only = sorted(target_articles - source_articles)
    else:
        line_items = [
            {"article": record["article"], "raw_article": record["raw_article"], "target_row": start_row + idx}
            for idx, record in enumerate(records_in_order)
        ]
        source_only = []
        target_only = []

    if len(line_items) > (total_by_container_row - start_row):
        start_row, total_by_container_row, total_row = prepare_target_rows(ws, len(line_items), target_cfg)

    issues = source_issues[:]
    for article in source_only:
        issues.append(
            {
                "level": "ERROR",
                "type": "extra_source_article",
                "article": article,
                "source_row": data_by_article[article]["source_row"] if data_by_article.get(article) else "",
                "field": "",
                "message": "Data form 中存在该 article，但 Packing List 明细区没有对应 article；未自动追加，避免改变目标清单范围。",
            }
        )
    for article in target_only:
        issues.append(
            {
                "level": "ERROR",
                "type": "missing_source_article",
                "article": article,
                "source_row": "",
                "field": "",
                "message": "Packing List 明细区存在该 article，但 Data form 中找不到对应数据；目标字段留空。",
            }
        )

    max_write_col = int(target_cfg["cbm_col"])
    clear_target_area(ws, start_row, total_by_container_row, max_write_col)

    field_to_col = {
        "quantity": int(target_cfg["quantity_col"]),
        "pcs_per_ctn": int(target_cfg["pcs_per_ctn_col"]),
        "total_ctn": int(target_cfg["total_ctn_col"]),
        "nw_outer": int(target_cfg["nw_outer_col"]),
        "gw_outer": int(target_cfg["gw_outer_col"]),
        "total_nw": int(target_cfg["total_nw_col"]),
        "total_gw": int(target_cfg["total_gw_col"]),
        "cbm": int(target_cfg["cbm_col"]),
    }

    log_rows = []
    for offset, item in enumerate(line_items):
        row_idx = start_row + offset
        article = item["article"]
        raw_article = item["raw_article"]
        record = data_by_article.get(article)
        ws.cell(row_idx, int(target_cfg["article_col"])).value = raw_article
        description_col = int(target_cfg.get("description_col") or 0)
        if description_col:
            ws.cell(row_idx, description_col).value = descriptions.get(article)

        row_issue_fields = []
        if record is None:
            row_issue_fields = list(field_to_col)
        else:
            for field, col_idx in field_to_col.items():
                value = record["values"].get(field)
                if value is None:
                    row_issue_fields.append(field)
                ws.cell(row_idx, col_idx).value = value

        log_rows.append(
            {
                "target_row": row_idx,
                "article_number": raw_article,
                "normalized_article": article,
                "source_row": record["source_row"] if record else "",
                "status": "filled" if record and not row_issue_fields else "filled_with_blanks" if record else "blank_no_valid_source",
                "blank_fields": ";".join(row_issue_fields),
                **{field: record["values"].get(field) if record else "" for field in field_to_col},
            }
        )

    last_item_row = start_row + len(line_items) - 1
    write_totals(ws, start_row, last_item_row, total_by_container_row, total_row, target_cfg)

    output_xlsx = save_workbook_with_fallback(wb, output_xlsx)
    write_log(log_csv, log_rows)
    summary = write_report(report_md, output_xlsx, packing_xlsx, issues, log_rows, records_in_order, line_items, config)
    return output_xlsx, log_rows, issues, summary


def write_log(log_csv: Path, log_rows):
    with log_csv.open("w", newline="", encoding="utf-8-sig") as f:
        fieldnames = list(log_rows[0].keys()) if log_rows else ["target_row"]
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(log_rows)


def md_escape(value) -> str:
    text = "" if value is None else str(value)
    return text.replace("|", "\\|").replace("\n", " ")


def write_report(report_md: Path, output_xlsx: Path, packing_xlsx: Path, issues, log_rows, records_in_order, line_items, config):
    issue_counts = Counter(issue["level"] for issue in issues)
    blank_field_counts = Counter()
    for row in log_rows:
        for field in str(row.get("blank_fields") or "").split(";"):
            if field:
                blank_field_counts[field] += 1

    generated_at = datetime.now().isoformat(timespec="seconds")
    lines = [
        "# YP Packing List 检查报告",
        "",
        f"- 生成时间：{generated_at}",
        f"- Packing List 模板：`{packing_xlsx}`",
        f"- 输出文件：`{output_xlsx}`",
        f"- Data form article 数量：{len(records_in_order)}",
        f"- Packing List 明细行数量：{len(line_items)}",
        f"- 已完整填入行数：{sum(1 for row in log_rows if row['status'] == 'filled')}",
        f"- 有字段留空行数：{sum(1 for row in log_rows if row['status'] != 'filled')}",
        f"- 错误：{issue_counts.get('ERROR', 0)}",
        f"- 警告：{issue_counts.get('WARNING', 0)}",
        "",
        "## 字段映射",
        "",
        "| Packing List 字段 | Data form 字段 | 处理规则 |",
        "|---|---|---|",
        "| ART NO. | Article number | 按 article 精确对应 |",
        "| QUANTITY,PCS | 数量 | 缺失或非数字则留空 |",
        "| PCS/CTN | Pcs | 缺失或非数字则留空 |",
        "| TOTAL,CTN | 箱数 | 缺失或非数字则留空 |",
        "| 第一组 N.W. (KGS) | NW outer carton (kg) | 缺失或非数字则留空 |",
        "| 第一组 G.W. (KGS) | GW outer carton (kg) | 缺失或非数字则留空 |",
        "| 第二组 N.W. (KGS) | 总净重 | 缺失或非数字则留空 |",
        "| 第二组 G.W. (KGS) | 总毛重 | 缺失或非数字则留空 |",
        "| CBM | 总体积 | 缺失或非数字则留空 |",
        "",
        "## 留空字段统计",
        "",
        "| 字段 | 留空次数 |",
        "|---|---:|",
    ]
    if blank_field_counts:
        for field, count in sorted(blank_field_counts.items()):
            lines.append(f"| {md_escape(FIELD_LABELS.get(field, field))} | {count} |")
    else:
        lines.append("| 无 | 0 |")

    lines.extend(["", "## 检查问题", "", "| 级别 | 类型 | Article | 源行 | 字段 | 说明 |", "|---|---|---:|---:|---|---|"])
    if issues:
        for issue in issues:
            lines.append(
                "| "
                + " | ".join(
                    [
                        md_escape(issue.get("level")),
                        md_escape(issue.get("type")),
                        md_escape(issue.get("article")),
                        md_escape(issue.get("source_row")),
                        md_escape(FIELD_LABELS.get(issue.get("field"), issue.get("field"))),
                        md_escape(issue.get("message")),
                    ]
                )
                + " |"
            )
    else:
        lines.append("| OK | no_issue |  |  |  | 未发现数据完整性问题 |")

    lines.extend(["", "## 明细写入结果", "", "| 目标行 | Article | 源行 | 状态 | 留空字段 |", "|---:|---:|---:|---|---|"])
    for row in log_rows:
        blank_fields = [
            FIELD_LABELS.get(field, field)
            for field in str(row.get("blank_fields") or "").split(";")
            if field
        ]
        lines.append(
            f"| {md_escape(row['target_row'])} | {md_escape(row['normalized_article'])} | "
            f"{md_escape(row['source_row'])} | {md_escape(row['status'])} | {md_escape('; '.join(blank_fields))} |"
        )

    report_md.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return {
        "generated_at": generated_at,
        "error_count": issue_counts.get("ERROR", 0),
        "warning_count": issue_counts.get("WARNING", 0),
        "blank_field_counts": dict(blank_field_counts),
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-form-xlsx", required=True)
    parser.add_argument("--packing-xlsx", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--config", required=True)
    args = parser.parse_args()

    data_form_xlsx = Path(args.data_form_xlsx)
    packing_xlsx = Path(args.packing_xlsx)
    output_dir = Path(args.output_dir)
    config = load_config(Path(args.config))
    output_cfg = config["output"]

    output_dir.mkdir(parents=True, exist_ok=True)
    output_xlsx = output_dir / derive_output_name(packing_xlsx, output_cfg["xlsx_suffix"])
    log_csv = output_dir / output_cfg["match_log_name"]
    report_md = output_dir / output_cfg["report_name"]
    summary_path = output_dir / output_cfg["summary_name"]

    records, data_by_article, source_issues = load_data_form(data_form_xlsx, config)
    output_xlsx, log_rows, issues, report_summary = fill_packing_list(
        packing_xlsx,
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
        "data_form_xlsx": str(data_form_xlsx),
        "packing_template_xlsx": str(packing_xlsx),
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
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
