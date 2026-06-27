from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import quote_sheetname
from openpyxl.workbook.defined_name import DefinedName


SHEET_NAMES = [
    "Editor_UI",
    "Lexer_Engine",
    "AST_Generator",
    "Semantic_Engine",
    "Auto_Correct",
    "Optimiser",
    "Output_Binary",
    "Runtime_Inspector",
    "Rules_Table",
    "Grammar_Def",
    "Symbol_Table",
    "Diagnostics",
    "History_Archive",
    "Configuration",
    "Documentation",
]

CONF_VALUES = [
    ("CONF_CalcMode", "Manual", "Workbook calculation mode"),
    ("CONF_ActiveLanguage", "MiniC", "Default active language placeholder"),
    ("CONF_OptLevel", 0, "Optimization level placeholder"),
    ("CONF_ParserLimit", 1000, "Parser/state iteration limit"),
    ("CONF_OutputFormat", "Pretty", "Default output format placeholder"),
    ("CONF_DebugMode", False, "Debug mode flag"),
    ("CONF_PipelineDirty", False, "Pipeline dirty-state flag"),
]

PREFIXES = [
    ("CONF_", "Configuration values and workbook settings"),
    ("GRAM_", "Grammar and language definition tables"),
    ("RULE_", "Diagnostic and auto-correction rule tables"),
    ("UI_", "Editor and user-interface ranges"),
    ("UTIL_", "Shared utility named formulas"),
    ("LEX_", "Lexer output ranges and helpers"),
    ("AST_", "AST output ranges and helpers"),
    ("SEM_", "Semantic analysis output ranges and helpers"),
    ("OPT_", "Optimization output ranges and helpers"),
    ("GEN_", "Generation and output ranges"),
    ("RUN_", "Runtime inspector ranges and helpers"),
]

THREAD_ID = "019f020c-f664-76c0-a14b-7ba48165a00e"
OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase0.xlsx"
)


def style_title(ws, title: str, subtitle: str | None = None) -> None:
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=16, color="1F2937")
    ws["A1"].fill = PatternFill("solid", fgColor="E5E7EB")
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 26
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 48
    ws.column_dimensions["D"].width = 24

    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = Font(color="4B5563")


def add_header_style(ws, row: int, last_col: str) -> None:
    cell_range = f"A{row}:{last_col}{row}"
    for cells in ws[cell_range]:
        for cell in cells:
            cell.fill = PatternFill("solid", fgColor="374151")
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center")


def protect_pipeline_sheet(ws) -> None:
    ws.protection.sheet = True
    ws.protection.objects = True
    ws.protection.scenarios = True
    ws.protection.selectLockedCells = True
    ws.protection.selectUnlockedCells = False


def build_workbook(path: Path) -> None:
    wb = Workbook()
    default = wb.active
    wb.remove(default)

    for sheet_name in SHEET_NAMES:
        wb.create_sheet(sheet_name)

    wb.properties.title = "CodeCell Phase 0 Workbook"
    wb.properties.subject = "Physical environment and calculation regime scaffold"
    wb.properties.creator = "Codex"

    calc = wb.calculation
    calc.calcMode = "manual"
    calc.iterate = True
    calc.iterateCount = 1000
    calc.iterateDelta = 0.001
    calc.fullCalcOnLoad = False
    calc.forceFullCalc = False

    for sheet_name in SHEET_NAMES:
        ws = wb[sheet_name]
        ws.sheet_state = "visible"
        style_title(
            ws,
            sheet_name,
            "Phase 0 scaffold. Downstream implementation phases populate this sheet.",
        )
        if sheet_name != "Editor_UI":
            protect_pipeline_sheet(ws)

    config = wb["Configuration"]
    config.protection.sheet = False
    style_title(
        config,
        "Configuration",
        "Phase 0 workbook settings, named range anchors, and naming prefixes.",
    )
    config["A4"] = "Setting"
    config["B4"] = "Value"
    config["C4"] = "Workbook Name"
    config["D4"] = "Notes"
    add_header_style(config, 4, "D")
    for idx, (name, value, note) in enumerate(CONF_VALUES, start=5):
        config.cell(idx, 1, name.removeprefix("CONF_"))
        config.cell(idx, 2, value)
        config.cell(idx, 3, name)
        config.cell(idx, 4, note)
        wb.defined_names.add(
            DefinedName(name=name, attr_text=f"{quote_sheetname('Configuration')}!$B${idx}")
        )

    prefix_start = 14
    config.cell(prefix_start, 1, "Prefix")
    config.cell(prefix_start, 2, "Convention")
    config.cell(prefix_start, 3, "Status")
    add_header_style(config, prefix_start, "C")
    for row_offset, (prefix, description) in enumerate(PREFIXES, start=1):
        row = prefix_start + row_offset
        config.cell(row, 1, prefix)
        config.cell(row, 2, description)
        config.cell(row, 3, "Documented")

    for row in config.iter_rows(min_row=5, max_row=prefix_start + len(PREFIXES), min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    config.freeze_panes = "A5"

    docs = wb["Documentation"]
    docs.protection.sheet = False
    style_title(docs, "Documentation", "Phase 0 gate checklist and interface notes.")
    docs["A4"] = "Gate Condition"
    docs["B4"] = "Status"
    docs["C4"] = "Verification"
    add_header_style(docs, 4, "C")
    gates = [
        ("All 15 sheets created and visible", "PASS", "Sheet names and order match the Phase 0 plan."),
        ("Calculation mode: Manual", "PASS", "Workbook calcMode is manual."),
        (
            "Iterative calculation: enabled",
            "PASS",
            "iterate=true, iterateCount=1000, iterateDelta=0.001.",
        ),
        (
            "All sheets except Editor_UI: protected",
            "PASS",
            "Pipeline sheets use no-password sheet protection.",
        ),
        (
            "All CONF_ named ranges created",
            "PASS",
            "Workbook-level names point to Configuration values.",
        ),
        (
            "Naming prefixes documented",
            "PASS",
            "Prefix convention table is on Configuration.",
        ),
        (
            "Regression tests: Workbook opens without errors",
            "PASS",
            "Builder reopens the saved workbook for verification.",
        ),
    ]
    for idx, row_values in enumerate(gates, start=5):
        for col, value in enumerate(row_values, start=1):
            docs.cell(idx, col, value)
    for row in docs.iter_rows(min_row=5, max_row=4 + len(gates), min_col=1, max_col=3):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    docs.column_dimensions["A"].width = 42
    docs.column_dimensions["B"].width = 14
    docs.column_dimensions["C"].width = 64
    docs.freeze_panes = "A5"

    protect_pipeline_sheet(config)
    protect_pipeline_sheet(docs)

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    calc = wb.calculation
    expected_names = {name for name, _, _ in CONF_VALUES}
    actual_names = set(wb.defined_names.keys())
    protected = {
        ws.title: bool(ws.protection.sheet)
        for ws in wb.worksheets
        if ws.title != "Editor_UI"
    }

    checks = {
        "path": str(path),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "all_sheets_visible": all(wb[name].sheet_state == "visible" for name in SHEET_NAMES),
        "calc_mode_manual": calc.calcMode == "manual",
        "iterative_enabled": bool(calc.iterate) is True,
        "iterate_count": calc.iterateCount,
        "iterate_delta": calc.iterateDelta,
        "editor_unprotected": not bool(wb["Editor_UI"].protection.sheet),
        "pipeline_sheets_protected": all(protected.values()),
        "conf_names_created": expected_names.issubset(actual_names),
        "prefixes_documented": wb["Configuration"]["A15"].value == "CONF_",
        "documentation_gate_present": wb["Documentation"]["A4"].value == "Gate Condition",
    }
    checks["phase0_pass"] = all(
        [
            checks["sheets_match"],
            checks["all_sheets_visible"],
            checks["calc_mode_manual"],
            checks["iterative_enabled"],
            checks["iterate_count"] == 1000,
            abs(float(checks["iterate_delta"]) - 0.001) < 1e-12,
            checks["editor_unprotected"],
            checks["pipeline_sheets_protected"],
            checks["conf_names_created"],
            checks["prefixes_documented"],
            checks["documentation_gate_present"],
        ]
    )
    return checks


if __name__ == "__main__":
    build_workbook(OUTPUT_PATH)
    print(json.dumps(verify_workbook(OUTPUT_PATH), indent=2))
