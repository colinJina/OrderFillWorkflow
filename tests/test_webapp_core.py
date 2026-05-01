import json
import shutil
import unittest
import uuid
from pathlib import Path

import openpyxl

from webapp.extractors import extract_with_python
from webapp.main import parse_workflow_selection, safe_filename, validate_requested_files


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


if __name__ == "__main__":
    unittest.main()
