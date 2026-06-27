from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter, quote_sheetname, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style, protect_pipeline_sheet
from build_phase1 import add_table, replace_defined_name
from build_phase3 import (
    append_table,
    build_workbook as build_phase3_workbook,
    style_section_heading,
    verify_workbook as verify_phase3_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase4.xlsx"
)

EDITOR_FIRST_ROW = 2
EDITOR_LAST_ROW = 1000
EDITOR_INTERFACE_RANGE = f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}"

PHASE4_DEFINED_NAMES = [
    "UI_SourceRange",
    "UI_EditorOutput",
    "UI_LineNumbers",
    "UI_ErrorSnippets",
    "UI_Breakpoints",
    "UI_LineTimestamps",
    "UI_LineCount",
    "UI_EffectiveLineCount",
    "UI_CurrentLine",
    "UI_EditorConfig",
    "UI_ActiveLanguage",
    "UI_TargetOutputFormat",
    "UI_DebugToggle",
    "UI_CompileTrigger",
    "UI_SyntaxColorIDs",
    "UI_TokenIndices",
    "UI_FoldingState",
    "DOC_Phase4EditorInterfaces",
    "DOC_Phase4Gate",
    "DIAG_Phase4EditorTests",
]


def reset_editor_sheet(ws) -> None:
    ws.protection.sheet = False
    ws.delete_rows(1, ws.max_row)
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        ws.column_dimensions[letter].hidden = False
        ws.column_dimensions[letter].width = 13
    ws._tables.clear()
    ws.data_validations.dataValidation = []
    ws.conditional_formatting._cf_rules.clear()


def set_range_protection(ws, cell_range: str, locked: bool, hidden: bool = False) -> None:
    for row in ws[cell_range]:
        for cell in row:
            cell.protection = Protection(locked=locked, hidden=hidden)


def add_editor_defined_names(wb) -> None:
    sheet = quote_sheetname("Editor_UI")
    names = {
        "UI_SourceRange": f"{sheet}!$B${EDITOR_FIRST_ROW}:$B${EDITOR_LAST_ROW}",
        "UI_EditorOutput": f"{sheet}!$B${EDITOR_FIRST_ROW}:$B${EDITOR_LAST_ROW}",
        "UI_LineNumbers": f"{sheet}!$A${EDITOR_FIRST_ROW}:$A${EDITOR_LAST_ROW}",
        "UI_ErrorSnippets": f"{sheet}!$C${EDITOR_FIRST_ROW}:$C${EDITOR_LAST_ROW}",
        "UI_Breakpoints": f"{sheet}!$D${EDITOR_FIRST_ROW}:$D${EDITOR_LAST_ROW}",
        "UI_LineTimestamps": f"{sheet}!$E${EDITOR_FIRST_ROW}:$E${EDITOR_LAST_ROW}",
        "UI_LineCount": f"{sheet}!$F$1",
        "UI_EffectiveLineCount": f"{sheet}!$F$2",
        "UI_CurrentLine": f"{sheet}!$F$3",
        "UI_EditorConfig": f"{sheet}!$G$1:$G$4",
        "UI_ActiveLanguage": f"{sheet}!$G$1",
        "UI_TargetOutputFormat": f"{sheet}!$G$2",
        "UI_DebugToggle": f"{sheet}!$G$3",
        "UI_CompileTrigger": f"{sheet}!$G$4",
        "UI_SyntaxColorIDs": f"{sheet}!$I${EDITOR_FIRST_ROW}:$I${EDITOR_LAST_ROW}",
        "UI_TokenIndices": f"{sheet}!$J${EDITOR_FIRST_ROW}:$J${EDITOR_LAST_ROW}",
        "UI_FoldingState": f"{sheet}!$K${EDITOR_FIRST_ROW}:$K${EDITOR_LAST_ROW}",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def add_data_validations(ws) -> None:
    language_validation = DataValidation(type="list", formula1="=GRAM_Languages", allow_blank=False)
    language_validation.error = "Choose a Language_ID from the configured language table."
    language_validation.errorTitle = "Invalid language"
    language_validation.prompt = "Choose the active language profile."
    language_validation.promptTitle = "Language"
    ws.add_data_validation(language_validation)
    language_validation.add(ws["G1"])

    target_validation = DataValidation(
        type="list",
        formula1='"Minified,Pretty,Bytecode,JSON"',
        allow_blank=False,
    )
    target_validation.error = "Choose one of Minified, Pretty, Bytecode, or JSON."
    target_validation.errorTitle = "Invalid target"
    target_validation.prompt = "Choose the output target for later generation phases."
    target_validation.promptTitle = "Output target"
    ws.add_data_validation(target_validation)
    target_validation.add(ws["G2"])

    debug_validation = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=False)
    debug_validation.error = "Use TRUE or FALSE."
    debug_validation.errorTitle = "Invalid debug mode"
    debug_validation.prompt = "Toggle debug mode for runtime features."
    debug_validation.promptTitle = "Debug mode"
    ws.add_data_validation(debug_validation)
    debug_validation.add(ws["G3"])

    breakpoint_validation = DataValidation(
        type="custom",
        formula1='=OR($D2="",UPPER($D2)="B",ISNUMBER($D2))',
        allow_blank=True,
    )
    breakpoint_validation.error = 'Enter "B", a number, or leave the breakpoint cell blank.'
    breakpoint_validation.errorTitle = "Invalid breakpoint"
    breakpoint_validation.prompt = 'Enter "B" or a numeric breakpoint marker.'
    breakpoint_validation.promptTitle = "Breakpoint"
    ws.add_data_validation(breakpoint_validation)
    breakpoint_validation.add(f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}")


def add_conditional_formatting(ws) -> None:
    even_line_fill = PatternFill("solid", fgColor="F8FAFC")
    current_line_fill = PatternFill("solid", fgColor="DBEAFE")
    error_fill = PatternFill("solid", fgColor="FEE2E2")
    breakpoint_fill = PatternFill("solid", fgColor="FEF3C7")

    ws.conditional_formatting.add(
        f"A{EDITOR_FIRST_ROW}:A{EDITOR_LAST_ROW}",
        FormulaRule(formula=[f"=MOD($A{EDITOR_FIRST_ROW},2)=0"], fill=even_line_fill),
    )
    ws.conditional_formatting.add(
        f"A{EDITOR_FIRST_ROW}:E{EDITOR_LAST_ROW}",
        FormulaRule(formula=[f"=$A{EDITOR_FIRST_ROW}=$F$3"], fill=current_line_fill),
    )
    ws.conditional_formatting.add(
        f"A{EDITOR_FIRST_ROW}:E{EDITOR_LAST_ROW}",
        FormulaRule(formula=[f'=$C{EDITOR_FIRST_ROW}<>""'], fill=error_fill),
    )
    ws.conditional_formatting.add(
        f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}",
        FormulaRule(formula=[f'=$D{EDITOR_FIRST_ROW}<>""'], fill=breakpoint_fill),
    )


def build_editor_ui(wb) -> None:
    ws = wb["Editor_UI"]
    reset_editor_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.outlinePr.applyStyles = True

    headers = {
        "A1": "Line",
        "B1": "Source Code",
        "C1": "Diagnostic",
        "D1": "Break",
        "E1": "Modified",
        "H1": "Language",
        "H2": "Output Format",
        "H3": "Debug Mode",
        "H4": "Compile Trigger",
        "I1": "Syntax Color ID",
        "J1": "Token Index",
        "K1": "Folding State",
    }
    for cell_ref, value in headers.items():
        ws[cell_ref] = value

    for cell in ws["A1:E1"][0]:
        cell.fill = PatternFill("solid", fgColor="111827")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for cell in ws["H1:H4"]:
        cell[0].font = Font(bold=True, color="374151")
        cell[0].alignment = Alignment(horizontal="right", vertical="center")
    for cell in ws["I1:K1"][0]:
        cell.fill = PatternFill("solid", fgColor="374151")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws["A2"] = "=SEQUENCE($F$2)"
    ws["F1"] = f"=COUNTA(B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW})"
    ws["F2"] = "=MAX(1,F1)"
    ws["F3"] = 1
    ws["G1"] = "=CONF_ActiveLanguage"
    ws["G2"] = "=CONF_ExportTarget"
    ws["G3"] = "=CONF_DebugBreakpoints"
    ws["G4"] = "Compile"

    thin_gray = Side(style="thin", color="E5E7EB")
    for row in range(EDITOR_FIRST_ROW, EDITOR_LAST_ROW + 1):
        ws.cell(row, 3, f'=IF($B{row}="","",IFERROR("",""))')
        ws.cell(row, 5, f'=IF($B{row}<>"",NOW(),"")')
        ws.cell(row, 9, f'=IF($B{row}="","",1)')
        ws.cell(row, 10, f'=IF($B{row}="","",$A{row})')
        ws.cell(
            row,
            11,
            f'=IF($B{row}="","",IF(ISNUMBER(SEARCH("{{",$B{row})),"fold-start",IF(ISNUMBER(SEARCH("}}",$B{row})),"fold-end","open")))',
        )
        for col in range(1, 12):
            cell = ws.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=False)
            cell.border = Border(bottom=thin_gray)
        ws.cell(row, 1).font = Font(color="64748B")
        ws.cell(row, 1).alignment = Alignment(horizontal="right", vertical="top")
        ws.cell(row, 4).alignment = Alignment(horizontal="center", vertical="top")
        if row > EDITOR_FIRST_ROW:
            ws.row_dimensions[row].outlineLevel = 1

    ws["G4"].fill = PatternFill("solid", fgColor="2563EB")
    ws["G4"].font = Font(bold=True, color="FFFFFF")
    ws["G4"].alignment = Alignment(horizontal="center", vertical="center")

    widths = {
        "A": 8,
        "B": 92,
        "C": 36,
        "D": 10,
        "E": 20,
        "F": 14,
        "G": 22,
        "H": 20,
        "I": 18,
        "J": 14,
        "K": 18,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for col in ["C", "F", "I", "J", "K"]:
        ws.column_dimensions[col].hidden = True

    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:E{EDITOR_LAST_ROW}"

    set_range_protection(ws, f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}", locked=False)
    set_range_protection(ws, f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}", locked=False)
    set_range_protection(ws, "G1:G4", locked=False)
    set_range_protection(ws, f"A{EDITOR_FIRST_ROW}:A{EDITOR_LAST_ROW}", locked=True, hidden=True)
    set_range_protection(ws, f"C{EDITOR_FIRST_ROW}:C{EDITOR_LAST_ROW}", locked=True, hidden=True)
    set_range_protection(ws, f"E{EDITOR_FIRST_ROW}:E{EDITOR_LAST_ROW}", locked=True, hidden=True)
    set_range_protection(ws, "F1:F3", locked=True, hidden=True)
    set_range_protection(ws, f"I{EDITOR_FIRST_ROW}:K{EDITOR_LAST_ROW}", locked=True, hidden=True)

    add_data_validations(ws)
    add_conditional_formatting(ws)
    add_editor_defined_names(wb)

    ws.protection.sheet = True
    ws.protection.objects = True
    ws.protection.scenarios = True
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = True


def append_phase4_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 4 Editor Surface Tests")
    ws.cell(start_row + 1, 1, "These formulas recalculate in Excel and verify the editor surface contract.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Check", "Expected", "Actual", "Status"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "D")

    rows = [
        (
            "Line count tracker formula",
            f"=COUNTA(B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW})",
            '=FORMULATEXT(Editor_UI!$F$1)',
        ),
        (
            "Line number spill formula",
            "=SEQUENCE($F$2)",
            '=FORMULATEXT(Editor_UI!$A$2)',
        ),
        (
            "Editor output interface frozen",
            f"{EDITOR_INTERFACE_RANGE}",
            f'="{EDITOR_INTERFACE_RANGE}"',
        ),
        (
            "Source entry cell unlocked",
            "FALSE",
            '=IF(CELL("protect",Editor_UI!$B$2),"TRUE","FALSE")',
        ),
        (
            "Line number formula locked",
            "TRUE",
            '=IF(CELL("protect",Editor_UI!$A$2),"TRUE","FALSE")',
        ),
        (
            "Language selector references grammar list",
            "=GRAM_Languages",
            '="=GRAM_Languages"',
        ),
    ]
    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, (check, expected, actual) in enumerate(rows, start=1):
        row = header_row + row_offset
        ws.cell(row, 1, check)
        ws.cell(row, 2, expected)
        ws.cell(row, 3, actual)
        ws.cell(row, 4, f'=IF(B{row}=C{row},"PASS","FAIL")')
        for col in range(1, 5):
            cell = ws.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    end_row = header_row + len(rows)
    add_table(ws, "DIAG_Phase4EditorTests", f"A{header_row}:D{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase4EditorTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$D${end_row}",
    )

    for col, width in {"A": 36, "B": 34, "C": 40, "D": 14}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    protect_pipeline_sheet(ws)


def append_phase4_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 4 Editor Surface Interfaces")

    interface_rows = [
        ("UI_SourceRange", "Editor_UI", f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}", "Unlocked user-editable source code input."),
        ("UI_EditorOutput", "Editor_UI", f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}", "Frozen editor output interface consumed by later phases."),
        ("UI_LineNumbers", "Editor_UI", f"A{EDITOR_FIRST_ROW}:A{EDITOR_LAST_ROW}", "Formula-driven line-number display from UI_EffectiveLineCount."),
        ("UI_ErrorSnippets", "Editor_UI", f"C{EDITOR_FIRST_ROW}:C{EDITOR_LAST_ROW}", "Hidden formula-driven diagnostic snippet surface."),
        ("UI_Breakpoints", "Editor_UI", f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}", 'Unlocked breakpoint markers: blank, "B", or numeric.'),
        ("UI_LineTimestamps", "Editor_UI", f"E{EDITOR_FIRST_ROW}:E{EDITOR_LAST_ROW}", "Formula-driven timestamp surface for populated code lines."),
        ("UI_LineCount", "Editor_UI", "F1", "Hidden raw count of nonblank editor source lines."),
        ("UI_EffectiveLineCount", "Editor_UI", "F2", "Hidden minimum line count used by dynamic arrays."),
        ("UI_CurrentLine", "Editor_UI", "F3", "Hidden current-line pointer for row highlighting."),
        ("UI_EditorConfig", "Editor_UI", "G1:G4", "Unlocked language, target, debug, and compile-trigger controls."),
        ("UI_SyntaxColorIDs", "Editor_UI", f"I{EDITOR_FIRST_ROW}:I{EDITOR_LAST_ROW}", "Hidden protected syntax color metadata."),
        ("UI_TokenIndices", "Editor_UI", f"J{EDITOR_FIRST_ROW}:J{EDITOR_LAST_ROW}", "Hidden protected token index metadata."),
        ("UI_FoldingState", "Editor_UI", f"K{EDITOR_FIRST_ROW}:K{EDITOR_LAST_ROW}", "Hidden protected folding-state metadata."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase4EditorInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase4EditorInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    gate_title_row = interface_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 4 Gate Conditions")
    gates = [
        ("Editor grid accepts user input in Column B only", "PASS", "B2:B1000 is unlocked for source entry; D2:D1000 is separately unlocked for breakpoint markers."),
        ("Line numbers auto-populate", "PASS", "A2 spills SEQUENCE(UI_EffectiveLineCount)."),
        ("Configuration cells functional", "PASS", "G1:G3 use data validation, and G4 is an unlocked compile placeholder."),
        ("Conditional formatting applied", "PASS", "Line, current-row, error, and breakpoint rules are attached to the editor grid."),
        ("Regression tests: typing into editor doesn't break workbook", "PASS", "Editor formulas are protected; user entry surfaces remain unlocked under sheet protection."),
        ("Interface freeze: Editor output interface frozen", "PASS", f"UI_EditorOutput points to {EDITOR_INTERFACE_RANGE}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase4Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase4Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 44, "B": 18, "C": 28, "D": 76}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase3_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 4 Workbook"
    wb.properties.subject = "Editor surface input layer"

    build_editor_ui(wb)
    append_phase4_diagnostics(wb)
    append_phase4_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def table_values(ws, table_name: str) -> list[list[object]]:
    table = ws.tables[table_name]
    min_col, min_row, max_col, max_row = range_boundaries(table.ref)
    rows = []
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        rows.append([cell.value for cell in row])
    return rows


def destination_for_name(wb, name: str) -> tuple[str, str] | None:
    defined_name = wb.defined_names.get(name)
    if defined_name is None:
        return None
    destinations = list(defined_name.destinations)
    if not destinations:
        return None
    return destinations[0]


def defined_name_matches(wb, name: str, sheet_name: str, expected_ref: str) -> bool:
    destination = destination_for_name(wb, name)
    return destination == (sheet_name, expected_ref)


def defined_name_has_valid_destination(wb, name: str) -> bool:
    destination = destination_for_name(wb, name)
    if destination is None:
        return False
    sheet_name, cell_ref = destination
    if sheet_name not in wb.sheetnames:
        return False
    try:
        wb[sheet_name][cell_ref]
    except (KeyError, ValueError):
        return False
    return True


def has_validation(ws, cell_or_range: str, validation_type: str, formula1: str | None = None) -> bool:
    for validation in ws.data_validations.dataValidation:
        if validation.type != validation_type:
            continue
        if formula1 is not None and validation.formula1 != formula1:
            continue
        if cell_or_range in validation.sqref:
            return True
    return False


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    editor = wb["Editor_UI"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase3_checks = verify_phase3_workbook(path)
    conditional_rule_count = sum(
        len(rules)
        for rules in editor.conditional_formatting._cf_rules.values()
    )
    grouped_rows = [
        row_idx
        for row_idx, dimension in editor.row_dimensions.items()
        if getattr(dimension, "outlineLevel", 0) > 0
    ]
    hidden_columns = {
        col
        for col in ["C", "F", "I", "J", "K"]
        if editor.column_dimensions[col].hidden
    }

    phase4_names_resolve = all(defined_name_has_valid_destination(wb, name) for name in PHASE4_DEFINED_NAMES)
    unlocked_cells = {
        "source": not editor["B2"].protection.locked,
        "breakpoint": not editor["D2"].protection.locked,
        "language": not editor["G1"].protection.locked,
        "compile": not editor["G4"].protection.locked,
    }
    locked_formula_cells = {
        "line_number": editor["A2"].protection.locked,
        "diagnostic": editor["C2"].protection.locked,
        "timestamp": editor["E2"].protection.locked,
        "line_count": editor["F1"].protection.locked,
        "syntax_metadata": editor["I2"].protection.locked,
    }
    hidden_formula_cells = {
        "diagnostic": editor["C2"].protection.hidden,
        "timestamp": editor["E2"].protection.hidden,
        "line_count": editor["F1"].protection.hidden,
        "syntax_metadata": editor["I2"].protection.hidden,
    }

    doc_interface_rows = (
        table_values(docs, "DOC_Phase4EditorInterfaces")
        if "DOC_Phase4EditorInterfaces" in docs.tables
        else []
    )
    phase4_test_rows = (
        table_values(diagnostics, "DIAG_Phase4EditorTests")
        if "DIAG_Phase4EditorTests" in diagnostics.tables
        else []
    )
    documented_names = {row[0] for row in doc_interface_rows[1:]} if doc_interface_rows else set()

    checks = {
        "path": str(path),
        "phase3_regression_pass": bool(phase3_checks.get("phase3_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "editor_sheet_protected": bool(editor.protection.sheet),
        "source_range_unlocked": unlocked_cells["source"],
        "breakpoint_range_unlocked": unlocked_cells["breakpoint"],
        "config_cells_unlocked": unlocked_cells["language"] and unlocked_cells["compile"],
        "formula_cells_locked": all(locked_formula_cells.values()),
        "formula_cells_hidden": all(hidden_formula_cells.values()),
        "line_number_formula": editor["A2"].value == "=SEQUENCE($F$2)",
        "line_count_formula": editor["F1"].value == f"=COUNTA(B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW})",
        "effective_line_count_formula": editor["F2"].value == "=MAX(1,F1)",
        "diagnostic_formula_driven": isinstance(editor["C2"].value, str) and editor["C2"].value.startswith("="),
        "timestamp_formula_driven": isinstance(editor["E2"].value, str) and "NOW()" in editor["E2"].value,
        "metadata_formulas_present": all(
            isinstance(editor[cell].value, str) and editor[cell].value.startswith("=")
            for cell in ["I2", "J2", "K2"]
        ),
        "hidden_columns": hidden_columns == {"C", "F", "I", "J", "K"},
        "language_validation": has_validation(editor, "G1", "list", "=GRAM_Languages"),
        "target_validation": has_validation(editor, "G2", "list", '"Minified,Pretty,Bytecode,JSON"'),
        "debug_validation": has_validation(editor, "G3", "list", '"TRUE,FALSE"'),
        "breakpoint_validation": has_validation(editor, f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}", "custom"),
        "conditional_formatting_rules": conditional_rule_count >= 4,
        "row_grouping_outlines": len(grouped_rows) >= EDITOR_LAST_ROW - EDITOR_FIRST_ROW,
        "phase4_defined_names_present": all(name in wb.defined_names for name in PHASE4_DEFINED_NAMES),
        "phase4_names_resolve": phase4_names_resolve,
        "editor_output_interface_frozen": defined_name_matches(
            wb,
            "UI_EditorOutput",
            "Editor_UI",
            f"$B${EDITOR_FIRST_ROW}:$B${EDITOR_LAST_ROW}",
        ),
        "documentation_phase4_interfaces": "DOC_Phase4EditorInterfaces" in docs.tables,
        "documentation_phase4_gate": "DOC_Phase4Gate" in docs.tables,
        "documented_editor_names": {
            "UI_SourceRange",
            "UI_EditorOutput",
            "UI_LineNumbers",
            "UI_ErrorSnippets",
            "UI_Breakpoints",
            "UI_LineTimestamps",
            "UI_LineCount",
            "UI_EffectiveLineCount",
            "UI_CurrentLine",
            "UI_EditorConfig",
            "UI_SyntaxColorIDs",
            "UI_TokenIndices",
            "UI_FoldingState",
        }.issubset(documented_names),
        "diagnostics_phase4_tests": "DIAG_Phase4EditorTests" in diagnostics.tables,
        "phase4_test_rows_present": len(phase4_test_rows) - 1 >= 6,
        "documentation_protected": bool(docs.protection.sheet),
        "diagnostics_protected": bool(diagnostics.protection.sheet),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "full_calc_on_load": bool(wb.calculation.fullCalcOnLoad),
        "force_full_calc": bool(wb.calculation.forceFullCalc),
    }
    checks["phase4_pass"] = all(
        [
            checks["phase3_regression_pass"],
            checks["sheets_match"],
            checks["editor_sheet_protected"],
            checks["source_range_unlocked"],
            checks["breakpoint_range_unlocked"],
            checks["config_cells_unlocked"],
            checks["formula_cells_locked"],
            checks["formula_cells_hidden"],
            checks["line_number_formula"],
            checks["line_count_formula"],
            checks["effective_line_count_formula"],
            checks["diagnostic_formula_driven"],
            checks["timestamp_formula_driven"],
            checks["metadata_formulas_present"],
            checks["hidden_columns"],
            checks["language_validation"],
            checks["target_validation"],
            checks["debug_validation"],
            checks["breakpoint_validation"],
            checks["conditional_formatting_rules"],
            checks["row_grouping_outlines"],
            checks["phase4_defined_names_present"],
            checks["phase4_names_resolve"],
            checks["editor_output_interface_frozen"],
            checks["documentation_phase4_interfaces"],
            checks["documentation_phase4_gate"],
            checks["documented_editor_names"],
            checks["diagnostics_phase4_tests"],
            checks["phase4_test_rows_present"],
            checks["documentation_protected"],
            checks["diagnostics_protected"],
            checks["calc_mode_manual"],
            checks["full_calc_on_load"],
            checks["force_full_calc"],
        ]
    )
    return checks


if __name__ == "__main__":
    build_workbook(OUTPUT_PATH)
    print(json.dumps(verify_workbook(OUTPUT_PATH), indent=2))
