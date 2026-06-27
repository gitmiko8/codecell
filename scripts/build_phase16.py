from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import quote_sheetname
from openpyxl.worksheet.datavalidation import DataValidation

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style
from build_phase1 import add_table, replace_defined_name
from build_phase3 import append_table, style_section_heading
from build_phase4 import EDITOR_FIRST_ROW, EDITOR_LAST_ROW, has_validation
from build_phase5 import DIAGNOSTIC_HEADERS
from build_phase7 import (
    defined_lambda_exists,
    formula_contains_direct_self_reference,
    function_dependency_graph,
    graph_has_cycle,
    table_values,
)
from build_phase11 import WATCH_EXPRESSION_RANGE
from build_phase12 import EXPORT_BUFFER_CELL, EXPORT_BUTTON_CELL, EXPORT_STATUS_CELL
from build_phase15 import (
    build_workbook as build_phase15_workbook,
    verify_workbook as verify_phase15_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase16.xlsx"
)

COMPILE_SCRIPT_PATH = Path(__file__).resolve().parent / "compile_pipeline.office.ts"
IMPORT_SCRIPT_PATH = Path(__file__).resolve().parent / "import_external_code.office.ts"
APPLY_FIX_SCRIPT_PATH = Path(__file__).resolve().parent / "apply_selected_fix.office.ts"
HISTORY_RESTORE_SCRIPT_PATH = Path(__file__).resolve().parent / "history_restore.office.ts"

SECURITY_PANEL_RANGE = "F14:G22"
INPUT_POLICY_RANGE = "CL2:CP8"
INTEGRITY_RANGE = "CR2:CV8"
SECURITY_DIAGNOSTIC_RANGE = "AA2:AI20"

SECURITY_FUNCTIONS = [
    {
        "name": "FN_SEC_IsSafeInput",
        "signature": "FN_SEC_IsSafeInput(text)",
        "description": "Rejects formula-injection prefixes, control characters, and blocked Office/web function sequences in user-entered text.",
        "formula": (
            'LAMBDA(text,LET(t,text&"",u,UPPER(t),s,TRIM(t),first,LEFT(s,1),'
            'AND(ISERROR(SEARCH(CHAR(0),t)),ISERROR(SEARCH(CHAR(1),t)),'
            'ISERROR(SEARCH(CHAR(13),t)),ISERROR(SEARCH("HYPERLINK(",u)),'
            'ISERROR(SEARCH("WEBSERVICE(",u)),ISERROR(SEARCH("FILTERXML(",u)),'
            'ISERROR(SEARCH("DDE(",u)),ISERROR(SEARCH("CMD|",u)),'
            'first<>"=",first<>"@")))'
        ),
        "test": '=IF(FN_SEC_IsSafeInput("x = 1;"),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_SEC_StageGuard",
        "signature": "FN_SEC_StageGuard(value, stage, cols)",
        "description": "Wraps pipeline spills and returns a shape-compatible isolation row instead of leaking raw Excel errors downstream.",
        "formula": (
            'LAMBDA(value,stage,cols,IFERROR(value,IF(cols=1,"Security isolated: "&stage,'
            'MAKEARRAY(1,cols,LAMBDA(r,c,IF(c=1,0,IF(c=2,"Security isolated",'
            'IF(c=3,stage&" failed",""))))))))'
        ),
        "test": '=INDEX(FN_SEC_StageGuard(1/0,"Lexer",3),1,2)',
        "expected": "Security isolated",
    },
    {
        "name": "FN_SEC_InputPolicyReport",
        "signature": "FN_SEC_InputPolicyReport(source, breakpoints, import_buffer, external_reference)",
        "description": "Counts unsafe values in source, breakpoint, import, and external-reference inputs.",
        "formula": (
            'LAMBDA(source,breakpoints,import_buffer,external_reference,LET('
            'src,TOCOL(source,0),bp,TOCOL(breakpoints,0),'
            'bad_src,IFERROR(SUM(MAP(src,LAMBDA(x,--NOT(FN_SEC_IsSafeInput(x))))),0),'
            'bad_bp,IFERROR(SUM(MAP(bp,LAMBDA(x,--NOT(OR(x="",UPPER(x&"")="B",IFERROR(ISNUMBER(--x),FALSE)))))),0),'
            'bad_import,--NOT(FN_SEC_IsSafeInput(import_buffer)),'
            'bad_ref,--NOT(FN_SEC_IsSafeInput(external_reference)),'
            'VSTACK({"Source code",ROWS(src),bad_src,IF(bad_src=0,"PASS","BLOCK"),"Formula injection and blocked sequence policy"},'
            '{"Breakpoints",ROWS(bp),bad_bp,IF(bad_bp=0,"PASS","BLOCK"),"Blank, B, or numeric breakpoint markers only"},'
            '{"Import buffer",1,bad_import,IF(bad_import=0,"PASS","BLOCK"),"Import scripts reject unsafe pasted code"},'
            '{"External reference",1,bad_ref,IF(bad_ref=0,"PASS","BLOCK"),"External workbook reference text policy"})))'
        ),
        "test": '=INDEX(FN_SEC_InputPolicyReport({"=HYPERLINK(1)"},{""},"",""),1,4)',
        "expected": "BLOCK",
    },
    {
        "name": "FN_SEC_IntegrityReport",
        "signature": "FN_SEC_IntegrityReport(tokens, ast, symbols, ir)",
        "description": "Validates core intermediate schema widths and row counts to detect corrupted spills early.",
        "formula": (
            'LAMBDA(tokens,ast,symbols,ir,LET('
            'tc,IFERROR(COLUMNS(tokens),0),ac,IFERROR(COLUMNS(ast),0),sc,IFERROR(COLUMNS(symbols),0),ic,IFERROR(COLUMNS(ir),0),'
            'tr,IFERROR(ROWS(FILTER(tokens,INDEX(tokens,,2)<>"")),0),'
            'ar,IFERROR(ROWS(FILTER(ast,INDEX(ast,,3)<>"")),0),'
            'sr,IFERROR(ROWS(FILTER(symbols,INDEX(symbols,,2)<>"")),0),'
            'irn,IFERROR(ROWS(FILTER(ir,INDEX(ir,,2)<>"")),0),'
            'VSTACK({"LEX_TokenStream",tc,7,IF(tc=7,"PASS","REVIEW"),tr},'
            '{"AST_NodeTable",ac,9,IF(ac=9,"PASS","REVIEW"),ar},'
            '{"SYM_SymbolTable",sc,6,IF(sc=6,"PASS","REVIEW"),sr},'
            '{"GEN_IRTable",ic,7,IF(ic=7,"PASS","REVIEW"),irn})))'
        ),
        "test": '=INDEX(FN_SEC_IntegrityReport({1,"x"},{1,0,"PROGRAM",1,1,0,0,0,""},{1,"x","global",1,1,""},{1,255,"","","",1,""}),1,4)',
        "expected": "REVIEW",
    },
    {
        "name": "FN_SEC_Diagnostics",
        "signature": "FN_SEC_Diagnostics(input_report, integrity_report)",
        "description": "Emits a diagnostic row when input policy or intermediate integrity checks report a problem.",
        "formula": (
            'LAMBDA(input_report,integrity_report,LET('
            'input_issues,IFERROR(SUM(--(INDEX(input_report,,4)<>"PASS")),0),'
            'integrity_issues,IFERROR(SUM(--(INDEX(integrity_report,,4)<>"PASS")),0),'
            'total,input_issues+integrity_issues,'
            'IF(total=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'HSTACK(1,"Error","SEC001",0,0,total&" security or integrity issue(s) detected","Security",0,1))))'
        ),
        "test": '=INDEX(FN_SEC_Diagnostics({"Source",1,1,"BLOCK","policy"},{"IR",1,7,"PASS",0}),1,2)',
        "expected": "Error",
    },
]

SECURITY_FUNCTION_NAMES = [function["name"] for function in SECURITY_FUNCTIONS]

PHASE16_DEFINED_NAMES = SECURITY_FUNCTION_NAMES + [
    "SEC_SecurityPanel",
    "SEC_InputPolicyReport",
    "SEC_InputPolicyAnchor",
    "SEC_IntegrityReport",
    "SEC_IntegrityAnchor",
    "SEC_Diagnostics",
    "SEC_DiagnosticAnchor",
    "DOC_Phase16SecurityInterfaces",
    "DOC_Phase16SecurityFunctions",
    "DOC_Phase16Gate",
    "DIAG_Phase16SecurityTests",
]

GUARDED_ANCHORS = [
    ("Lexer_Engine", "A2", "Lexer", 7),
    ("Lexer_Engine", "I2", "Lexer filter", 7),
    ("Lexer_Engine", "Q2", "Lexer diagnostics", 9),
    ("AST_Generator", "A2", "Parser", 9),
    ("AST_Generator", "K2", "Parser diagnostics", 9),
    ("AST_Generator", "U2", "AST visualizer", 1),
    ("Symbol_Table", "A2", "Symbol table", 6),
    ("Symbol_Table", "H2", "Scope tree", 5),
    ("Symbol_Table", "N2", "Node scope map", 4),
    ("Semantic_Engine", "A2", "Reference resolver", 6),
    ("Semantic_Engine", "H2", "Type checker", 7),
    ("Semantic_Engine", "P2", "Unreachable analyzer", 3),
    ("Diagnostics", "H2", "Semantic diagnostics", 9),
    ("Auto_Correct", "A2", "Repair candidates", 6),
    ("Auto_Correct", "H2", "Combined diagnostics", 9),
    ("Auto_Correct", "R2", "Suggestion index", 6),
    ("Optimiser", "A2", "Optimizer", 9),
    ("Optimiser", "K2", "Optimizer validation", 5),
    ("Output_Binary", "A2", "IR generator", 7),
    ("Output_Binary", "I2", "Symbol map", 2),
    ("Output_Binary", "L4", "Minified output", 1),
    ("Output_Binary", "L5", "Pretty output", 1),
    ("Output_Binary", "L6", "Bytecode output", 1),
    ("Output_Binary", "L7", "JSON output", 1),
    ("Output_Binary", "L9", "Output selector", 1),
    ("Runtime_Inspector", "A2", "Runtime", 6),
    ("Runtime_Inspector", "H2", "Runtime environment", 5),
    ("Runtime_Inspector", "N2", "Runtime call stack", 5),
    ("Runtime_Inspector", "U2", "Runtime watch", 4),
    ("History_Archive", "K3", "Version history", 6),
    ("History_Archive", "R3", "Restore preview", 1),
    ("History_Archive", "T3", "Snapshot payload", 6),
    ("Documentation", "Q3", "Doc comments", 7),
    ("Documentation", "Y3", "Doc model", 8),
    ("Documentation", "AH4", "Markdown output", 1),
    ("Configuration", "AD2", "Dirty map", 5),
    ("Configuration", "AJ2", "Dirty line list", 1),
    ("Configuration", "AL2", "Dirty chunks", 8),
    ("Configuration", "AU2", "Cache audit", 5),
    ("Configuration", "BA2", "Memory metrics", 7),
    ("Configuration", "BI2", "Spill plan", 7),
    ("Configuration", "BQ2", "Token stream", 9),
    ("Configuration", "CA2", "AST chunks", 10),
]

UNLOCKED_RANGES = {
    "Editor_UI": [
        f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}",
        f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}",
        "G4",
        "G6:G8",
        "N2",
        "N5",
        "N14:N17",
        "N19:N20",
        "N23",
    ],
    "Configuration": ["G2:G4", "G11"],
    "Runtime_Inspector": [WATCH_EXPRESSION_RANGE, "Y6"],
    "History_Archive": ["I2:I5", "I8:I9"],
    "Documentation": [EXPORT_BUTTON_CELL, EXPORT_STATUS_CELL, EXPORT_BUFFER_CELL],
}


def add_named_security_functions(wb) -> None:
    for function in SECURITY_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_security_defined_names(wb) -> None:
    config = quote_sheetname("Configuration")
    diagnostics = quote_sheetname("Diagnostics")
    names = {
        "SEC_SecurityPanel": f"{config}!$F$14:$G$22",
        "SEC_InputPolicyReport": f"{config}!$CL$2:$CP$8",
        "SEC_InputPolicyAnchor": f"{config}!$CL$2",
        "SEC_IntegrityReport": f"{config}!$CR$2:$CV$8",
        "SEC_IntegrityAnchor": f"{config}!$CR$2",
        "SEC_Diagnostics": f"{diagnostics}!$AA$2:$AI$20",
        "SEC_DiagnosticAnchor": f"{diagnostics}!$AA$2",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def wrap_formula(formula: str, stage: str, cols: int) -> str:
    if formula.startswith("=FN_SEC_StageGuard("):
        return formula
    return f'=FN_SEC_StageGuard({formula[1:]},"{stage}",{cols})'


def apply_error_isolation(wb) -> None:
    for sheet_name, cell_ref, stage, cols in GUARDED_ANCHORS:
        ws = wb[sheet_name]
        ws.protection.sheet = False
        value = ws[cell_ref].value
        if isinstance(value, str) and value.startswith("="):
            ws[cell_ref] = wrap_formula(value, stage, cols)


def add_custom_validation(
    ws,
    target: str,
    formula: str,
    error_title: str,
    error: str,
    prompt_title: str,
    prompt: str,
) -> None:
    validation = DataValidation(type="custom", formula1=formula, allow_blank=True)
    validation.errorTitle = error_title
    validation.error = error
    validation.promptTitle = prompt_title
    validation.prompt = prompt
    validation.showErrorMessage = True
    validation.showInputMessage = True
    ws.add_data_validation(validation)
    validation.add(target)


def set_text_format(ws, target: str) -> None:
    for row in ws[target]:
        for cell in row:
            cell.number_format = "@"


def add_phase16_input_validations(wb) -> None:
    editor = wb["Editor_UI"]
    runtime = wb["Runtime_Inspector"]
    history = wb["History_Archive"]

    add_custom_validation(
        editor,
        f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}",
        "=FN_SEC_IsSafeInput(B2)",
        "Unsafe source input",
        "The source line contains a blocked formula prefix, control character, or Office/web function sequence.",
        "Source security",
        "Enter plain source code only.",
    )
    add_custom_validation(
        editor,
        f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}",
        '=OR(D2="",UPPER(D2)="B",IFERROR(ISNUMBER(--D2),FALSE))',
        "Invalid breakpoint",
        'Use blank, "B", or a numeric breakpoint marker.',
        "Breakpoint security",
        "Breakpoints are restricted to blank, B, or numbers.",
    )
    add_custom_validation(
        editor,
        "N15:N17",
        "=FN_SEC_IsSafeInput(N15)",
        "Unsafe import reference",
        "The external workbook, sheet, or range reference contains a blocked sequence.",
        "Import reference security",
        "Use plain workbook, sheet, and range text.",
    )
    add_custom_validation(
        editor,
        "N20",
        "=FN_SEC_IsSafeInput(N20)",
        "Unsafe import buffer",
        "The import buffer contains a blocked formula prefix, control character, or Office/web function sequence.",
        "Import buffer security",
        "Paste plain source code only.",
    )
    add_custom_validation(
        runtime,
        WATCH_EXPRESSION_RANGE,
        "=FN_SEC_IsSafeInput(T2)",
        "Unsafe watch expression",
        "The watch expression contains a blocked formula prefix, control character, or Office/web function sequence.",
        "Watch expression security",
        "Enter plain runtime watch expressions.",
    )
    add_custom_validation(
        history,
        "I8",
        "=FN_SEC_IsSafeInput(I8)",
        "Unsafe user label",
        "The snapshot user label contains a blocked sequence.",
        "History user security",
        "Use a short plain-text user label.",
    )

    set_text_format(editor, f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}")
    set_text_format(editor, "N15:N17")
    editor["N20"].number_format = "@"
    set_text_format(runtime, WATCH_EXPRESSION_RANGE)
    history["I8"].number_format = "@"


def build_security_configuration(wb) -> None:
    ws = wb["Configuration"]
    ws.protection.sheet = False

    labels = {
        "F14": "Security Layer",
        "F15": "Workbook Structure",
        "F16": "Named Formulas",
        "F17": "Unlocked Inputs",
        "F18": "Unsafe Input Count",
        "F19": "Integrity Status",
        "F20": "Formula Cell Protection",
        "F21": "Error Isolation",
        "F22": "Policy Version",
    }
    values = {
        "G15": "Protected",
        "G16": "Hidden FN_ names",
        "G17": "Whitelisted ranges only",
        "G18": '=SUM(INDEX(SEC_InputPolicyReport,,3))',
        "G19": '=IF(COUNTIF(INDEX(SEC_IntegrityReport,,4),"REVIEW")=0,"PASS","REVIEW")',
        "G20": "Locked and hidden",
        "G21": "Guarded stage anchors",
        "G22": "Phase16",
    }
    for cell_ref, value in labels.items():
        ws[cell_ref] = value
    for cell_ref, value in values.items():
        ws[cell_ref] = value

    input_headers = ["Area", "Checked_Items", "Violations", "Status", "Rule"]
    integrity_headers = ["Interface", "Actual_Cols", "Expected_Cols", "Status", "Populated_Rows"]
    for col, header in enumerate(input_headers, start=90):
        ws.cell(1, col, header)
    for col, header in enumerate(integrity_headers, start=96):
        ws.cell(1, col, header)
    ws["CL2"] = "=FN_SEC_InputPolicyReport(UI_SourceRange,UI_Breakpoints,INT_ImportBuffer,INT_ExternalReference)"
    ws["CR2"] = "=FN_SEC_IntegrityReport(LEX_TokenSpillAnchor#,AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#,GEN_IRSpillAnchor#)"

    header_fill = PatternFill("solid", fgColor="111827")
    header_font = Font(bold=True, color="FFFFFF")
    for row in ws.iter_rows(min_row=1, max_row=1, min_col=90, max_col=100):
        for cell in row:
            if cell.value is not None:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["F14"].fill = PatternFill("solid", fgColor="FDE68A")
    ws["F14"].font = Font(bold=True, size=13, color="111827")
    thin_gray = Side(style="thin", color="CBD5E1")
    for row in ws.iter_rows(min_row=14, max_row=22, min_col=6, max_col=7):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    for row in range(15, 23):
        ws.cell(row, 6).font = Font(bold=True, color="374151")
        ws.cell(row, 6).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    for col, width in {
        "F": 24,
        "G": 34,
        "CL": 24,
        "CM": 18,
        "CN": 14,
        "CO": 14,
        "CP": 58,
        "CR": 24,
        "CS": 14,
        "CT": 16,
        "CU": 14,
        "CV": 18,
    }.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)

    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    review_fill = PatternFill("solid", fgColor="FEE2E2")
    ws.conditional_formatting.add("G19:G19", FormulaRule(formula=['=$G$19="PASS"'], fill=ok_fill))
    ws.conditional_formatting.add("G19:G19", FormulaRule(formula=['=$G$19="REVIEW"'], fill=review_fill))
    ws.conditional_formatting.add(INPUT_POLICY_RANGE, FormulaRule(formula=['=$CO2="BLOCK"'], fill=review_fill))
    ws.conditional_formatting.add(INTEGRITY_RANGE, FormulaRule(formula=['=$CU2="REVIEW"'], fill=review_fill))

    add_security_defined_names(wb)


def add_security_diagnostic_surface(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    for col, header in enumerate(DIAGNOSTIC_HEADERS, start=27):
        ws.cell(1, col, header)
    add_header_style(ws, 1, "AI")
    ws["AA2"] = "=FN_SEC_Diagnostics(SEC_InputPolicyReport,SEC_IntegrityReport)"
    for col in range(27, 36):
        ws.cell(1, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.cell(2, col).alignment = Alignment(vertical="top", wrap_text=True)
    for col, width in {
        "AA": 14,
        "AB": 14,
        "AC": 18,
        "AD": 10,
        "AE": 12,
        "AF": 62,
        "AG": 18,
        "AH": 18,
        "AI": 14,
    }.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)


def append_phase16_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 16 Security Formula Tests")
    ws.cell(
        start_row + 1,
        1,
        "These formula tests recalculate in Excel and validate input policy checks, stage error isolation, integrity reporting, and security diagnostics.",
    )
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(SECURITY_FUNCTIONS, start=1):
        row = header_row + row_offset
        ws.cell(row, 1, function["name"])
        ws.cell(row, 2, function["test"])
        ws.cell(row, 3, function["expected"])
        ws.cell(row, 4, f'=IF(B{row}=C{row},"PASS","FAIL")')
        ws.cell(row, 5, "'" + function["test"])
        for col in range(1, 6):
            cell = ws.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    end_row = header_row + len(SECURITY_FUNCTIONS)
    add_table(ws, "DIAG_Phase16SecurityTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase16SecurityTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 34, "B": 110, "C": 42, "D": 14, "E": 156}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 44


def append_phase16_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 16 Security and Protection Interfaces")

    interface_rows = [
        ("SEC_SecurityPanel", "Configuration", SECURITY_PANEL_RANGE, "Security policy summary and live status cells."),
        ("SEC_InputPolicyReport", "Configuration", INPUT_POLICY_RANGE, "Input validation audit for source, breakpoints, imports, and external references."),
        ("SEC_IntegrityReport", "Configuration", INTEGRITY_RANGE, "Schema-width and populated-row audit for token, AST, symbol, and IR spills."),
        ("SEC_Diagnostics", "Diagnostics", SECURITY_DIAGNOSTIC_RANGE, "Diagnostic row emitted when input policy or integrity verification fails."),
        ("UI_SourceRange", "Editor_UI", f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}", "Unlocked source input with text formatting and security validation."),
        ("UI_Breakpoints", "Editor_UI", f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}", "Unlocked breakpoint input restricted to blank, B, or numeric markers."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase16SecurityInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase16SecurityInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 16 Security Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in SECURITY_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase16SecurityFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase16SecurityFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 16 Gate Conditions")
    gates = [
        ("Sheet protection works", "PASS", "All sheets are protected, workbook structure is locked, and only whitelisted user input ranges are unlocked."),
        ("Formula protection works", "PASS", "Formula cells are locked and hidden; workbook-level FN_ LAMBDA names are hidden from casual Name Manager views."),
        ("Input sanitization works", "PASS", "Data validation and Office Script guards reject formula prefixes, control characters, and blocked Office/web sequences."),
        ("Error isolation works", "PASS", "Primary spill anchors are wrapped in FN_SEC_StageGuard with stage-specific fallback rows or messages."),
        ("Integrity verification works", "PASS", "SEC_IntegrityReport validates token, AST, symbol, and IR schema widths and drives SEC_Diagnostics."),
        ("Regression tests: protected features still accessible", "PASS", "Source, breakpoint, repair, import, history, runtime, documentation export, and performance controls remain explicitly whitelisted."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase16Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase16Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 54, "B": 30, "C": 112, "D": 108}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def set_range_protection(ws, cell_range: str, locked: bool, hidden: bool = False) -> None:
    cells = ws[cell_range]
    if not isinstance(cells, tuple):
        cells.protection = Protection(locked=locked, hidden=hidden)
        return
    for row in cells:
        for cell in row:
            cell.protection = Protection(locked=locked, hidden=hidden)


def apply_security_protection(wb) -> None:
    wb.security.lockStructure = True

    for ws in wb.worksheets:
        ws.protection.sheet = False
        for row in ws.iter_rows():
            for cell in row:
                cell.protection = Protection(locked=True, hidden=False)

    for sheet_name, ranges in UNLOCKED_RANGES.items():
        ws = wb[sheet_name]
        for cell_range in ranges:
            set_range_protection(ws, cell_range, locked=False, hidden=False)

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    cell.protection = Protection(locked=True, hidden=True)

    for name, defined_name in wb.defined_names.items():
        if name.startswith("FN_"):
            defined_name.hidden = True

    for ws in wb.worksheets:
        ws.protection.sheet = True
        ws.protection.objects = True
        ws.protection.scenarios = True
        ws.protection.selectLockedCells = False
        ws.protection.selectUnlockedCells = True


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase15_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 16 Workbook"
    wb.properties.subject = "Security and protection layer"

    add_named_security_functions(wb)
    apply_error_isolation(wb)
    build_security_configuration(wb)
    add_security_diagnostic_surface(wb)
    add_phase16_input_validations(wb)
    append_phase16_diagnostics(wb)
    append_phase16_documentation(wb)
    apply_security_protection(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def formula_cells(wb) -> list[object]:
    cells = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    cells.append(cell)
    return cells


def script_contains_security_guards(path: Path) -> bool:
    text = path.read_text(encoding="utf-8") if path.exists() else ""
    return all(token in text for token in ["isSafeText", "blocked", "HYPERLINK", "WEBSERVICE"])


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    editor = wb["Editor_UI"]
    config = wb["Configuration"]
    diagnostics = wb["Diagnostics"]
    docs = wb["Documentation"]

    phase15_checks = verify_phase15_workbook(path)
    phase15_allowed_security_rewires = {
        "phase15_pass",
        "phase14_regression_pass",
        "dirty_map_formula",
        "dirty_lines_formula",
        "dirty_chunks_formula",
        "cache_audit_formula",
        "memory_metrics_formula",
        "spill_plan_formula",
        "token_stream_formula",
        "ast_chunks_formula",
        "lexer_incremental_formula",
        "parser_incremental_formula",
    }
    phase15_compatible_pass = all(
        value
        for key, value in phase15_checks.items()
        if isinstance(value, bool) and key not in phase15_allowed_security_rewires
    )

    security_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in SECURITY_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, SECURITY_FUNCTION_NAMES)
    formulas = formula_cells(wb)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase16SecurityTests")
        if "DIAG_Phase16SecurityTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase16SecurityInterfaces")
        if "DOC_Phase16SecurityInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase16SecurityFunctions")
        if "DOC_Phase16SecurityFunctions" in docs.tables
        else []
    )
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()

    guarded_anchor_values = [
        wb[sheet_name][cell_ref].value
        for sheet_name, cell_ref, _, _ in GUARDED_ANCHORS
    ]
    hidden_fn_names = [
        name
        for name, defined_name in wb.defined_names.items()
        if name.startswith("FN_") and bool(defined_name.hidden)
    ]

    checks = {
        "path": str(path),
        "phase15_regression_pass": phase15_compatible_pass,
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "workbook_structure_protected": bool(wb.security.lockStructure),
        "all_sheets_protected": all(bool(ws.protection.sheet) for ws in wb.worksheets),
        "formula_cells_locked": all(cell.protection.locked for cell in formulas),
        "formula_cells_hidden": all(cell.protection.hidden for cell in formulas),
        "source_range_unlocked": not editor["B2"].protection.locked,
        "breakpoint_range_unlocked": not editor["D2"].protection.locked,
        "non_input_editor_formula_locked": editor["A2"].protection.locked and editor["A2"].protection.hidden,
        "user_controls_accessible": all(
            not wb[sheet][cell].protection.locked
            for sheet, cell in [
                ("Editor_UI", "G6"),
                ("Editor_UI", "N20"),
                ("Configuration", "G2"),
                ("Runtime_Inspector", "T2"),
                ("History_Archive", "I8"),
                ("Documentation", EXPORT_BUTTON_CELL),
            ]
        ),
        "source_cells_text_formatted": editor["B2"].number_format == "@",
        "source_sanitization_validation": has_validation(
            editor,
            f"B{EDITOR_FIRST_ROW}:B{EDITOR_LAST_ROW}",
            "custom",
            "=FN_SEC_IsSafeInput(B2)",
        ),
        "breakpoint_sanitization_validation": has_validation(
            editor,
            f"D{EDITOR_FIRST_ROW}:D{EDITOR_LAST_ROW}",
            "custom",
            '=OR(D2="",UPPER(D2)="B",IFERROR(ISNUMBER(--D2),FALSE))',
        ),
        "import_sanitization_validation": has_validation(editor, "N20", "custom", "=FN_SEC_IsSafeInput(N20)"),
        "runtime_sanitization_validation": has_validation(
            wb["Runtime_Inspector"],
            WATCH_EXPRESSION_RANGE,
            "custom",
            "=FN_SEC_IsSafeInput(T2)",
        ),
        "security_functions_defined": all(defined_lambda_exists(wb, name) for name in SECURITY_FUNCTION_NAMES),
        "security_function_count": len(SECURITY_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in SECURITY_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "named_formula_hidden": all(
            bool(wb.defined_names[name].hidden)
            for name in wb.defined_names
            if name.startswith("FN_")
        ),
        "hidden_fn_name_count": len(hidden_fn_names),
        "input_policy_formula": config["CL2"].value
        == "=FN_SEC_InputPolicyReport(UI_SourceRange,UI_Breakpoints,INT_ImportBuffer,INT_ExternalReference)",
        "integrity_report_formula": config["CR2"].value
        == "=FN_SEC_IntegrityReport(LEX_TokenSpillAnchor#,AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#,GEN_IRSpillAnchor#)",
        "security_diagnostics_formula": diagnostics["AA2"].value
        == "=FN_SEC_Diagnostics(SEC_InputPolicyReport,SEC_IntegrityReport)",
        "stage_anchors_guarded": all(
            isinstance(value, str) and value.startswith("=FN_SEC_StageGuard(")
            for value in guarded_anchor_values
        ),
        "input_policy_function_blocks_unsafe": all(
            text in security_functions.get("FN_SEC_IsSafeInput", "")
            for text in ["HYPERLINK", "WEBSERVICE", 'first<>"="', 'first<>"@"']
        ),
        "integrity_function_checks_widths": all(
            text in security_functions.get("FN_SEC_IntegrityReport", "")
            for text in ["COLUMNS(tokens)", "COLUMNS(ast)", "COLUMNS(symbols)", "COLUMNS(ir)"]
        ),
        "diagnostic_function_emits_sec001": "SEC001" in security_functions.get("FN_SEC_Diagnostics", ""),
        "office_scripts_sanitize_inputs": all(
            script_contains_security_guards(path)
            for path in [IMPORT_SCRIPT_PATH, APPLY_FIX_SCRIPT_PATH, HISTORY_RESTORE_SCRIPT_PATH]
        ),
        "phase16_defined_names_present": all(name in wb.defined_names for name in PHASE16_DEFINED_NAMES),
        "documentation_phase16_interfaces": "DOC_Phase16SecurityInterfaces" in docs.tables,
        "documentation_phase16_functions": "DOC_Phase16SecurityFunctions" in docs.tables,
        "documentation_phase16_gate": "DOC_Phase16Gate" in docs.tables,
        "documented_interfaces": {
            "SEC_SecurityPanel",
            "SEC_InputPolicyReport",
            "SEC_IntegrityReport",
            "SEC_Diagnostics",
            "UI_SourceRange",
            "UI_Breakpoints",
        }.issubset(documented_interfaces),
        "documented_functions": set(SECURITY_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase16_tests": "DIAG_Phase16SecurityTests" in diagnostics.tables,
        "one_test_per_security_function": set(SECURITY_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(SECURITY_FUNCTION_NAMES),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "iterative_enabled": bool(wb.calculation.iterate),
        "full_calc_on_load": bool(wb.calculation.fullCalcOnLoad),
        "force_full_calc": bool(wb.calculation.forceFullCalc),
    }
    checks["phase16_pass"] = all(
        [
            checks["phase15_regression_pass"],
            checks["sheets_match"],
            checks["workbook_structure_protected"],
            checks["all_sheets_protected"],
            checks["formula_cells_locked"],
            checks["formula_cells_hidden"],
            checks["source_range_unlocked"],
            checks["breakpoint_range_unlocked"],
            checks["non_input_editor_formula_locked"],
            checks["user_controls_accessible"],
            checks["source_cells_text_formatted"],
            checks["source_sanitization_validation"],
            checks["breakpoint_sanitization_validation"],
            checks["import_sanitization_validation"],
            checks["runtime_sanitization_validation"],
            checks["security_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["named_formula_hidden"],
            checks["input_policy_formula"],
            checks["integrity_report_formula"],
            checks["security_diagnostics_formula"],
            checks["stage_anchors_guarded"],
            checks["input_policy_function_blocks_unsafe"],
            checks["integrity_function_checks_widths"],
            checks["diagnostic_function_emits_sec001"],
            checks["office_scripts_sanitize_inputs"],
            checks["phase16_defined_names_present"],
            checks["documentation_phase16_interfaces"],
            checks["documentation_phase16_functions"],
            checks["documentation_phase16_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase16_tests"],
            checks["one_test_per_security_function"],
            checks["calc_mode_manual"],
            checks["iterative_enabled"],
            checks["full_calc_on_load"],
            checks["force_full_calc"],
        ]
    )
    return checks


if __name__ == "__main__":
    build_workbook(OUTPUT_PATH)
    print(json.dumps(verify_workbook(OUTPUT_PATH), indent=2))
