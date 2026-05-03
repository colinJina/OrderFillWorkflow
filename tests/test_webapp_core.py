import json
import sqlite3
import shutil
import unittest
import uuid
from pathlib import Path

import openpyxl

from webapp.extractors import extract_with_python
from webapp.order_control_store import load_preserved_order_control_statuses
from webapp.main import parse_workflow_selection, safe_filename, validate_requested_files
from scripts.process_order_fill import build_database


class WebAppCoreTests(unittest.TestCase):
    def test_parse_workflow_selection_accepts_json_and_csv(self):
        self.assertEqual(parse_workflow_selection('["order_fill","yp_invoice"]'), ["order_fill", "yp_invoice"])
        self.assertEqual(parse_workflow_selection("order_fill,yp_packing"), ["order_fill", "yp_packing"])

    def test_validate_requested_files_for_packing_only(self):
        missing = validate_requested_files(
            ["yp_packing"],
            {
                "order_control": False,
                "data_form": False,
                "completed_data_form": False,
                "invoice_template": False,
                "packing_template": True,
            },
        )
        self.assertEqual(missing, ["Completed Data form.xlsx"])

    def test_safe_filename_strips_path_characters(self):
        self.assertEqual(safe_filename("../bad:name.xls", "fallback.xls"), "bad_name.xls")

    def test_python_extractor_writes_raw_jsonl_shape_for_xlsx(self):
        tmp_root = Path.cwd() / ".tmp" / "tests"
        tmp_root.mkdir(parents=True, exist_ok=True)
        tmp_path = tmp_root / f"extractor-{uuid.uuid4().hex}"
        tmp_path.mkdir()
        self.addCleanup(shutil.rmtree, tmp_path, True)
        source = tmp_path / "order-control.xlsx"
        output = tmp_path / "rows.jsonl"

        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Orders"
        sheet.append(["Article", "Qty"])
        sheet.append(["A-100", 12])
        workbook.save(source)
        workbook.close()

        summary = extract_with_python(source, output)
        rows = [json.loads(line) for line in output.read_text(encoding="utf-8").splitlines()]

        self.assertEqual(summary["method"], "openpyxl")
        self.assertEqual(summary["rows"], 2)
        self.assertEqual(rows[0]["sheet_name"], "Orders")
        self.assertEqual(rows[1]["source_row"], 2)
        self.assertEqual(rows[1]["cells"], ["A-100", 12])

    def test_order_control_import_preserves_existing_statuses(self):
        tmp_root = Path.cwd() / ".tmp" / "tests"
        tmp_root.mkdir(parents=True, exist_ok=True)
        tmp_path = tmp_root / f"order-control-{uuid.uuid4().hex}"
        tmp_path.mkdir()
        self.addCleanup(shutil.rmtree, tmp_path, True)

        raw_jsonl = tmp_path / "order-control.jsonl"
        db_path = tmp_path / "order-control.sqlite"
        config_path = Path.cwd() / "scripts" / "config.json"
        config = json.loads(config_path.read_text(encoding="utf-8"))

        raw_jsonl.write_text(
            "\n".join(
                [
                    json.dumps(
                        {
                            "sheet_name": "Orders",
                            "source_row": 1,
                            "cells": [
                                "货号",
                                "订单数量",
                                "当前产品状态",
                                "外销合同号",
                                "进仓编号",
                                "包装方式",
                            ],
                        },
                        ensure_ascii=False,
                    ),
                    json.dumps(
                        {
                            "sheet_name": "Orders",
                            "source_row": 2,
                            "cells": ["A-100", 12, "", "C-1", "I-1", "Box"],
                        },
                        ensure_ascii=False,
                    ),
                ]
            ),
            encoding="utf-8",
        )

        conn, _ = build_database(raw_jsonl, db_path, config)
        try:
            conn.execute(
                "UPDATE order_control_status_records SET current_product_status = ? WHERE id = 1",
                ("待装柜",),
            )
            conn.commit()
        finally:
            conn.close()

        preserved = load_preserved_order_control_statuses(db_path, config)
        rebuilt_db = tmp_path / "order-control-rebuilt.sqlite"
        conn, _ = build_database(raw_jsonl, rebuilt_db, config, preserved_statuses=preserved)
        try:
            row = conn.execute(
                "SELECT current_product_status FROM order_control_status_records WHERE id = 1"
            ).fetchone()
        finally:
            conn.close()

        self.assertEqual(row[0], "待装柜")


if __name__ == "__main__":
    unittest.main()
