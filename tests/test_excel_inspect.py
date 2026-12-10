import json
import tempfile
import unittest
from pathlib import Path

import openpyxl
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table

from agentoffice.tools.excel.inspect import InspectWorkbookTool, inspect_workbook
from agentoffice.tools.excel.slots import classify_slot, collect_named_slots
from agentoffice.tools.excel.workspace import ExcelWorkspace


class TestExcelInspect(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.workspace_path = Path(self.temp_dir.name)
        self.workspace = ExcelWorkspace(workspace_dir=self.workspace_path)

        # Create a test workbook: test_data.xlsx
        self.wb_path = self.workspace_path / "test_data.xlsx"
        wb = openpyxl.Workbook()

        # Sheet 1: Summary with a formula
        ws1 = wb.active
        ws1.title = "Summary"
        ws1["A1"] = "Revenue"
        ws1["B1"] = 1000
        ws1["A2"] = "Tax"
        ws1["B2"] = "=B1*0.2"

        # Sheet 2: Orders with a native table
        ws2 = wb.create_sheet(title="Orders")
        ws2["A1"] = "Item"
        ws2["B1"] = "Price"
        ws2["A2"] = "Laptop"
        ws2["B2"] = 1200

        tab = Table(displayName="OrdersTable", ref="A1:B2")
        ws2.add_table(tab)

        # Named slots: settable single-cell names plus non-settable shapes
        wb.defined_names.add(DefinedName("TaxRate", attr_text="Summary!$C$1"))
        ws2.defined_names.add(DefinedName("LocalNote", attr_text="Orders!$C$1"))
        wb.defined_names.add(DefinedName("Quarterly", attr_text="Summary!$A$1:$B$2"))
        wb.defined_names.add(DefinedName("Commission", attr_text="0.05"))
        wb.defined_names.add(
            DefinedName("Computed", attr_text="=SUM(Summary!$B$1:$B$2)")
        )

        wb.save(self.wb_path)
        wb.close()

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_inspect_workbook_finds_sheets_formulas_and_tables(self):
        result = inspect_workbook(self.workspace, "test_data.xlsx")
        self.assertIn("sheet_names", result)
        self.assertIn("formulas", result)
        self.assertIn("tables", result)
        self.assertEqual(result["sheet_names"], ["Summary", "Orders"])
        self.assertEqual(result["formulas"][0]["formula"], "=B1*0.2")
        self.assertEqual(result["tables"][0]["name"], "OrdersTable")

    def test_inspect_reports_named_slots_across_scopes(self):
        result = inspect_workbook(self.workspace, "test_data.xlsx")
        slots = {s["name"]: s for s in result["named_slots"]}
        self.assertEqual(slots["TaxRate"]["scope"], "workbook")
        self.assertEqual(slots["TaxRate"]["ref"], "Summary!$C$1")
        self.assertEqual(slots["LocalNote"]["scope"], "Orders")

    def test_inspect_classifies_slot_settability(self):
        result = inspect_workbook(self.workspace, "test_data.xlsx")
        slots = {s["name"]: s for s in result["named_slots"]}
        self.assertTrue(slots["TaxRate"]["settable"])
        self.assertEqual(slots["TaxRate"]["kind"], "cell")
        self.assertEqual(slots["Quarterly"]["kind"], "range")
        self.assertFalse(slots["Quarterly"]["settable"])
        self.assertEqual(slots["Commission"]["kind"], "constant")
        self.assertFalse(slots["Commission"]["settable"])
        self.assertEqual(slots["Computed"]["kind"], "formula")
        self.assertFalse(slots["Computed"]["settable"])

    def test_classify_slot_multi_destination(self):
        defn = DefinedName("TwoCells", attr_text="Summary!$A$1,Summary!$B$2")
        self.assertEqual(classify_slot(defn), "multi")

    def test_classify_slot_handles_formula_expressions_and_broken_refs(self):
        expr_defn = DefinedName("Expr", attr_text="Summary!$A$1+$B$1")
        self.assertEqual(classify_slot(expr_defn), "formula")

        computed_defn = DefinedName("Computed", attr_text="Config!$B$2*2")
        self.assertEqual(classify_slot(computed_defn), "formula")

        ref_defn = DefinedName("Broken", attr_text="#REF!")
        self.assertEqual(classify_slot(ref_defn), "constant")

        bad_defn = DefinedName("BadCoord", attr_text="Summary!NOT_A_VALID_RANGE")
        self.assertEqual(classify_slot(bad_defn), "range")

        indirect_defn = DefinedName("Indirect", attr_text="Config!B2_Input")
        self.assertEqual(classify_slot(indirect_defn), "range")

        sum_no_equal = DefinedName("SumExpr", attr_text="SUM(Config!$B$2)")
        self.assertEqual(classify_slot(sum_no_equal), "formula")

        add_expr = DefinedName("AddExpr", attr_text="Config!$B$2+Config!$C$2")
        self.assertEqual(classify_slot(add_expr), "formula")

    def test_inspect_marks_ambiguous_slots_non_settable(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Config"
        wb.defined_names.add(DefinedName("Rate", attr_text="Config!$B$2"))
        ws.defined_names.add(DefinedName("Rate", attr_text="Config!$B$3"))
        wb.save(self.workspace_path / "ambig.xlsx")
        wb.close()

        result = inspect_workbook(self.workspace, "ambig.xlsx")
        rate_slots = [s for s in result["named_slots"] if s["name"] == "Rate"]
        self.assertEqual(len(rate_slots), 2)
        for s in rate_slots:
            self.assertEqual(s["kind"], "cell")
            self.assertFalse(s["settable"])

    def test_collect_named_slots_filters_internal_and_hidden(self):
        wb = openpyxl.Workbook()
        wb.defined_names.add(DefinedName("TaxRate", attr_text="Summary!$B$2"))
        wb.defined_names.add(
            DefinedName("_xlnm.Print_Area", attr_text="Summary!$A$1:$B$2")
        )
        wb.defined_names.add(
            DefinedName("Secret", attr_text="Summary!$B$5", hidden=True)
        )
        names = [name for name, _, _ in collect_named_slots(wb)]
        self.assertEqual(names, ["TaxRate"])

    def test_inspect_tool_execution(self):
        tool = InspectWorkbookTool(workspace=self.workspace)
        result = tool.execute("test_data.xlsx")
        self.assertEqual(result["active_sheet"], "Summary")
        self.assertEqual(result["sheet_names"], ["Summary", "Orders"])
        self.assertEqual(result["tables"][0]["name"], "OrdersTable")

    def test_inspect_tool_error_handling(self):
        tool = InspectWorkbookTool(workspace=self.workspace)
        result = tool.execute("nonexistent.xlsx")
        self.assertIn("error", result)
        self.assertIn("FileNotFoundError", result["error"])

    def test_inspect_reports_merged_cells_per_sheet(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Report"
        ws["A1"] = "Title"
        ws.merge_cells("A1:C1")
        ws["A2"] = "Group"
        ws.merge_cells("A2:A3")
        plain = wb.create_sheet("Plain")
        plain["A1"] = "No merges"
        wb.save(self.workspace_path / "merged.xlsx")
        wb.close()

        result = inspect_workbook(self.workspace, "merged.xlsx")
        self.assertEqual(
            result["sheet_details"]["Report"]["merged_cells"],
            ["A1:C1", "A2:A3"],
        )
        self.assertEqual(result["sheet_details"]["Report"]["merged_cells_count"], 2)
        self.assertFalse(result["sheet_details"]["Report"]["merged_cells_truncated"])
        self.assertEqual(result["sheet_details"]["Plain"]["merged_cells"], [])
        self.assertEqual(result["sheet_details"]["Plain"]["merged_cells_count"], 0)
        self.assertFalse(result["sheet_details"]["Plain"]["merged_cells_truncated"])

    def test_inspect_caps_merged_cells_with_count_and_truncation(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Report"
        for row in range(1, 151):
            ws.merge_cells(f"A{row}:B{row}")
        wb.save(self.workspace_path / "many_merged.xlsx")
        wb.close()

        result = inspect_workbook(self.workspace, "many_merged.xlsx")
        details = result["sheet_details"]["Report"]
        self.assertEqual(details["merged_cells_count"], 150)
        self.assertEqual(len(details["merged_cells"]), 100)
        self.assertTrue(details["merged_cells_truncated"])

    def test_large_merged_ranges_keep_trailing_fields_within_clamp(self):
        # CodeRabbit PR #12: merged_cells precedes formulas/tables/named_slots,
        # so an unbounded merged list must not push those fields past
        # AgentMemory's 40,000-char clamp.
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Report"
        for row in range(1, 3001):
            ws.merge_cells(f"A{row}:B{row}")
        ws["D1"] = "=1+1"
        data = wb.create_sheet("Data")
        data["A1"] = "Item"
        data["B1"] = "Price"
        data["A2"] = "Pen"
        data["B2"] = 2
        data.add_table(Table(displayName="DataTable", ref="A1:B2"))
        wb.defined_names.add(DefinedName("MySlot", attr_text="Data!$B$2"))
        wb.save(self.workspace_path / "big_merged.xlsx")
        wb.close()

        result = inspect_workbook(self.workspace, "big_merged.xlsx")
        serialized = json.dumps(result, default=str)
        self.assertLessEqual(len(serialized), 40_000)
        for field in ("formulas", "tables", "named_slots"):
            self.assertIn(field, result)
            self.assertIn(f'"{field}"', serialized[:40_000])
        self.assertEqual(result["formulas"][0]["formula"], "=1+1")
        self.assertEqual(result["tables"][0]["name"], "DataTable")
        self.assertEqual(result["named_slots"][0]["name"], "MySlot")
        details = result["sheet_details"]["Report"]
        self.assertEqual(details["merged_cells_count"], 3000)
        self.assertTrue(details["merged_cells_truncated"])
        self.assertLess(len(details["merged_cells"]), 3000)

    def test_large_formulas_keep_trailing_fields_within_clamp(self):
        # The whole result must be bounded, not just merged_cells:
        # thousands of formulas must not crowd out tables/named_slots.
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Calc"
        for row in range(1, 2001):
            ws[f"A{row}"] = f"=B{row}+1"
        data = wb.create_sheet("Data")
        data["A1"] = "Item"
        data["B1"] = "Price"
        data["A2"] = "Pen"
        data["B2"] = 2
        data.add_table(Table(displayName="DataTable", ref="A1:B2"))
        wb.defined_names.add(DefinedName("MySlot", attr_text="Data!$B$2"))
        wb.save(self.workspace_path / "many_formulas.xlsx")
        wb.close()

        result = inspect_workbook(self.workspace, "many_formulas.xlsx")
        serialized = json.dumps(result, default=str)
        self.assertLessEqual(len(serialized), 40_000)
        self.assertEqual(result["formulas_count"], 2000)
        self.assertTrue(result["formulas_truncated"])
        self.assertLess(len(result["formulas"]), 2000)
        self.assertEqual(result["tables"][0]["name"], "DataTable")
        self.assertEqual(result["named_slots"][0]["name"], "MySlot")
        self.assertFalse(result["tables_truncated"])
        self.assertFalse(result["named_slots_truncated"])
