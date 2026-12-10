import json
from pathlib import Path
from typing import Any

from agentoffice.core.tool import BaseTool
from agentoffice.tools.excel.guards import is_formula
from agentoffice.tools.excel.slots import classify_slot, collect_named_slots
from agentoffice.tools.excel.workspace import ExcelWorkspace

# Per-list caps keep a single field from dominating the tool result. Every
# capped list is accompanied by a ``*_count`` (true total) and a
# ``*_truncated`` flag so the agent can tell its view is partial.
MAX_MERGED_CELLS_PER_SHEET = 100
MAX_FORMULAS = 1000
MAX_TABLES = 1000
MAX_NAMED_SLOTS = 1000

# Whole-result budget: AgentMemory.add_tool_message keeps only the first
# 40,000 characters of a tool result, so a result larger than that would
# silently lose whichever fields happen to be serialized last
# (formulas/tables/named_slots follow sheet_details). Keeping the
# serialized result within this budget guarantees those fields survive.
MAX_INSPECT_RESULT_CHARS = 40_000


def _serialized_len(result: dict[str, Any]) -> int:
    return len(json.dumps(result, default=str))


def _refresh_truncation_flags(result: dict[str, Any]) -> None:
    for details in result["sheet_details"].values():
        details["merged_cells_truncated"] = (
            len(details["merged_cells"]) < details["merged_cells_count"]
        )
    for field in ("formulas", "tables", "named_slots"):
        result[f"{field}_truncated"] = len(result[field]) < result[f"{field}_count"]


def _halve(items: list) -> None:
    """Drop the second half of ``items`` in place, keeping its prefix."""
    del items[len(items) // 2 :]


def _bound_result_size(result: dict[str, Any]) -> dict[str, Any]:
    """Shrink list fields until the serialized result fits the budget.

    Merged ranges are sacrificed first (they precede the other fields in
    the serialized output and are the most likely to be voluminous),
    then formulas, named_slots, and tables. Keys are never removed, so
    ``formulas``, ``tables``, and ``named_slots`` always remain present.
    """
    if _serialized_len(result) <= MAX_INSPECT_RESULT_CHARS:
        return result

    while _serialized_len(result) > MAX_INSPECT_RESULT_CHARS:
        merged_lists = [
            details["merged_cells"]
            for details in result["sheet_details"].values()
            if details["merged_cells"]
        ]
        if not merged_lists:
            break
        _halve(max(merged_lists, key=len))

    for field in ("formulas", "named_slots", "tables"):
        while _serialized_len(result) > MAX_INSPECT_RESULT_CHARS and result[field]:
            _halve(result[field])

    # Pathological fallback (e.g. very many sheets): drop trailing sheets
    # so the remaining fields still fit instead of being clamped away.
    while (
        _serialized_len(result) > MAX_INSPECT_RESULT_CHARS
        and len(result["sheet_details"]) > 1
    ):
        last_sheet = next(reversed(result["sheet_details"]))
        del result["sheet_details"][last_sheet]
        if result["sheet_names"] and result["sheet_names"][-1] == last_sheet:
            result["sheet_names"].pop()

    _refresh_truncation_flags(result)
    return result


def inspect_workbook(
    workspace: ExcelWorkspace, file_name: str | Path
) -> dict[str, Any]:
    """Inspect workbook structure, sheet dimensions, formula locations, native tables, and named slots.

    Args:
        workspace: Workspace environment managing the file.
        file_name: Name or relative path of the Excel workbook in the workspace.

    Returns:
        A dictionary containing sheet_names, active_sheet, sheet_details,
        formulas, tables, and discoverable named_slots. List fields
        (merged_cells per sheet, formulas, tables, named_slots) are
        capped and paired with ``*_count``/``*_truncated`` fields, and
        the whole result is bounded so the trailing fields cannot be
        pushed out by the tool-output size clamp in AgentMemory.
    """
    with workspace.open_workbook(file_name) as wb:
        sheet_details = {}
        for ws in wb.worksheets:
            merged_cells = sorted(str(r) for r in ws.merged_cells.ranges)
            sheet_details[ws.title] = {
                "dimensions": ws.dimensions,
                "max_row": ws.max_row,
                "max_column": ws.max_column,
                "is_protected": ws.protection.sheet,
                "merged_cells": merged_cells[:MAX_MERGED_CELLS_PER_SHEET],
                "merged_cells_count": len(merged_cells),
                "merged_cells_truncated": len(merged_cells)
                > MAX_MERGED_CELLS_PER_SHEET,
            }
        formulas = [
            {"sheet": ws.title, "cell": cell.coordinate, "formula": cell.value}
            for ws in wb.worksheets
            for row in ws.iter_rows()
            for cell in row
            if is_formula(cell)
        ]
        tables = [
            {"sheet": ws.title, "name": t.name, "range": t.ref}
            for ws in wb.worksheets
            for t in ws.tables.values()
        ]
        from collections import Counter

        raw_slots = collect_named_slots(wb)
        name_counts = Counter(name for name, _, _ in raw_slots)
        named_slots = [
            {
                "name": name,
                "scope": scope,
                "ref": defn.attr_text or defn.value,
                "kind": (kind := classify_slot(defn)),
                "settable": (kind == "cell" and name_counts[name] == 1),
            }
            for name, scope, defn in raw_slots
        ]
        result = {
            "sheet_names": list(sheet_details.keys()),
            "active_sheet": wb.active.title if wb.active else None,
            "sheet_details": sheet_details,
            "formulas": formulas[:MAX_FORMULAS],
            "formulas_count": len(formulas),
            "formulas_truncated": len(formulas) > MAX_FORMULAS,
            "tables": tables[:MAX_TABLES],
            "tables_count": len(tables),
            "tables_truncated": len(tables) > MAX_TABLES,
            "named_slots": named_slots[:MAX_NAMED_SLOTS],
            "named_slots_count": len(named_slots),
            "named_slots_truncated": len(named_slots) > MAX_NAMED_SLOTS,
        }
        return _bound_result_size(result)


class InspectWorkbookTool(BaseTool):
    """Tool adapter exposing workbook structural inspection to the agent."""

    def __init__(self, workspace: ExcelWorkspace):
        self.workspace = workspace
        super().__init__(
            name="inspect_workbook",
            description=(
                "Inspect workbook structure and return sheet names, active sheet, "
                "sheet details (dimensions, protection, merged_cells), formulas, "
                "tables, and named_slots (defined names with a 'kind' and "
                "'settable' flag; only settable=true, kind='cell' names can be "
                "updated via the set_slot action of update_workbook). "
                "Voluminous lists (merged_cells, formulas, tables, named_slots) "
                "are capped and paired with '<field>_count' and "
                "'<field>_truncated' fields, so a *_truncated=true list is partial."
            ),
            parameters={
                "type": "object",
                "properties": {
                    "file_name": {
                        "type": "string",
                        "description": "Name of the Excel workbook file in the workspace directory to inspect (e.g. 'data.xlsx').",
                    }
                },
                "required": ["file_name"],
            },
        )

    def execute(self, file_name: str) -> dict[str, Any]:
        if not file_name:
            return {
                "status": "error",
                "error": "ValueError: Parameter 'file_name' is required.",
            }
        try:
            return inspect_workbook(self.workspace, file_name)
        except Exception as e:
            return {"status": "error", "error": f"{type(e).__name__}: {str(e)}"}
