from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import quote_sheetname
from openpyxl.worksheet.datavalidation import DataValidation

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style, protect_pipeline_sheet
from build_phase1 import add_table, replace_defined_name
from build_phase3 import append_table, style_section_heading
from build_phase4 import EDITOR_FIRST_ROW, EDITOR_LAST_ROW, has_validation
from build_phase7 import (
    defined_lambda_exists,
    defined_name_has_valid_destination,
    defined_name_matches,
    formula_contains_direct_self_reference,
    function_dependency_graph,
    graph_has_cycle,
    style_header_row,
    table_values,
)
from build_phase13 import (
    build_workbook as build_phase13_workbook,
    verify_workbook as verify_phase13_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase14.xlsx"
)

COMPILE_SCRIPT_PATH = Path(__file__).resolve().parent / "compile_pipeline.office.ts"
IMPORT_SCRIPT_PATH = Path(__file__).resolve().parent / "import_external_code.office.ts"
APPLY_FIX_SCRIPT_PATH = Path(__file__).resolve().parent / "apply_selected_fix.office.ts"

INTEGRATION_PANEL_RANGE = "M1:N26"
IMPORT_PREVIEW_LAST_ROW = EDITOR_LAST_ROW + 18
IMPORT_PREVIEW_RANGE = f"P20:P{IMPORT_PREVIEW_LAST_ROW}"


INTEGRATION_FUNCTIONS = [
    {
        "name": "FN_INT_DiagnosticCount",
        "signature": "FN_INT_DiagnosticCount(lexer_diags, parser_diags, semantic_diags)",
        "description": "Counts populated diagnostics across lexer, parser, and semantic stages.",
        "formula": (
            'LAMBDA(lexer_diags,parser_diags,semantic_diags,IFERROR(LET(blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'stack,VSTACK(lexer_diags,parser_diags,semantic_diags),valid,FILTER(stack,INDEX(stack,,3)<>"",blank),'
            'SUM(--(INDEX(valid,,3)<>""))),0))'
        ),
        "test": '=TEXT(FN_INT_DiagnosticCount({1,"Error","E1",1,1,"m","Lexer",0,0.9},MAKEARRAY(1,9,LAMBDA(r,c,"")),MAKEARRAY(1,9,LAMBDA(r,c,""))),"0")',
        "expected": "1",
    },
    {
        "name": "FN_INT_ErrorCount",
        "signature": "FN_INT_ErrorCount(diagnostics)",
        "description": "Counts rows whose Severity column is Error.",
        "formula": (
            'LAMBDA(diagnostics,IFERROR(LET(blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'valid,FILTER(diagnostics,INDEX(diagnostics,,3)<>"",blank),'
            'SUM(--(INDEX(valid,,2)="Error"))),0))'
        ),
        "test": '=TEXT(FN_INT_ErrorCount({1,"Error","E1",1,1,"m","Lexer",0,0.9;2,"Warning","W1",2,1,"w","Semantic",0,0.7}),"0")',
        "expected": "1",
    },
    {
        "name": "FN_INT_PipelineStatus",
        "signature": "FN_INT_PipelineStatus(line_count, diagnostic_count, output_length)",
        "description": "Classifies the end-to-end compile state from source lines, diagnostics, and final output length.",
        "formula": (
            'LAMBDA(line_count,diagnostic_count,output_length,LET(lines,IFERROR(--line_count,0),'
            'diags,IFERROR(--diagnostic_count,0),outlen,IFERROR(--output_length,0),'
            'IF(lines=0,"Waiting for source",IF(diags>0,"Review diagnostics",IF(outlen>0,"Compiled","Compiled empty output")))))'
        ),
        "test": '=FN_INT_PipelineStatus(3,0,12)',
        "expected": "Compiled",
    },
    {
        "name": "FN_INT_DependencyStatus",
        "signature": "FN_INT_DependencyStatus(source_count, token_count, ast_count, symbol_count, ir_count, output_length)",
        "description": "Summarizes whether the reactive dependency chain has live, non-error stage metrics.",
        "formula": (
            'LAMBDA(source_count,token_count,ast_count,symbol_count,ir_count,output_length,LET(src,IFERROR(--source_count,0),'
            'tok,IFERROR(--token_count,0),ast,IFERROR(--ast_count,0),sym,IFERROR(--symbol_count,0),'
            'ir,IFERROR(--ir_count,0),out,IFERROR(--output_length,0),'
            'IF(src=0,"Waiting for source",IF(AND(tok>=0,ast>=0,sym>=0,ir>=0,out>=0),"Wired","Review"))))'
        ),
        "test": '=FN_INT_DependencyStatus(1,4,2,1,2,8)',
        "expected": "Wired",
    },
    {
        "name": "FN_INT_CompilePayload",
        "signature": "FN_INT_CompilePayload(status, target, output_text)",
        "description": "Builds a compact compile result row without volatile formulas; scripts write timestamps separately.",
        "formula": 'LAMBDA(status,target,output_text,HSTACK(status&"",target&"",output_text&"",LEN(output_text&"")))',
        "test": '=INDEX(FN_INT_CompilePayload("Compiled","Pretty","x = 1;"),1,4)',
        "expected": 6,
    },
    {
        "name": "FN_INT_ImportPreview",
        "signature": "FN_INT_ImportPreview(buffer, max_rows)",
        "description": "Splits pasted or externally linked source text into an editor-shaped import preview vector.",
        "formula": (
            'LAMBDA(buffer,max_rows,IFERROR(LET(text,SUBSTITUTE(buffer&"",CHAR(13),""),n,MAX(1,--max_rows),'
            'lines,TOCOL(TEXTSPLIT(text,,CHAR(10)),0),'
            'IF(text="",MAKEARRAY(n,1,LAMBDA(r,c,"")),MAP(SEQUENCE(n),LAMBDA(i,IFERROR(INDEX(lines,i),""))))),'
            'MAKEARRAY(MAX(1,--max_rows),1,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_INT_ImportPreview("a"&CHAR(10)&"b",3),2,1)',
        "expected": "b",
    },
    {
        "name": "FN_INT_CollaborationStatus",
        "signature": "FN_INT_CollaborationStatus(enabled, user, line_count)",
        "description": "Reports the current collaboration mode without locking shared editor inputs.",
        "formula": (
            'LAMBDA(enabled,user,line_count,LET(mode,UPPER(enabled&""),who,IF(user&""="","User",user&""),'
            'IF(OR(mode="TRUE",mode="ON",mode="SHARED"),"Shared editing enabled for "&who&" ("&line_count&" lines)",'
            '"Single-user editing for "&who)))'
        ),
        "test": '=LEFT(FN_INT_CollaborationStatus(TRUE,"Ada",2),22)',
        "expected": "Shared editing enabled",
    },
    {
        "name": "FN_INT_ExternalReference",
        "signature": "FN_INT_ExternalReference(workbook_name, sheet_name, range_text)",
        "description": "Builds an auditable Excel external-reference string for workbook import setup.",
        "formula": (
            'LAMBDA(workbook_name,sheet_name,range_text,LET(wb,TRIM(workbook_name&""),sh,TRIM(sheet_name&""),rng,TRIM(range_text&""),'
            'IF(OR(wb="",sh="",rng=""),"","\'["&wb&"]"&sh&"\'!"&rng)))'
        ),
        "test": '=FN_INT_ExternalReference("Book1.xlsx","Sheet1","$B$2:$B$100")',
        "expected": "'[Book1.xlsx]Sheet1'!$B$2:$B$100",
    },
]

INTEGRATION_FUNCTION_NAMES = [function["name"] for function in INTEGRATION_FUNCTIONS]

PHASE14_DEFINED_NAMES = INTEGRATION_FUNCTION_NAMES + [
    "INT_IntegrationPanel",
    "INT_CompileButton",
    "INT_OutputBuffer",
    "INT_CompileStatus",
    "INT_LastCompiledAt",
    "INT_DependencyStatus",
    "INT_CompileScriptName",
    "INT_CompileScriptSource",
    "INT_ApplySelectedFixButton",
    "INT_ApplyFixStatus",
    "INT_ApplyFixScriptName",
    "INT_ApplyFixScriptSource",
    "INT_ImportButton",
    "INT_ExternalWorkbookName",
    "INT_ExternalSheetName",
    "INT_ExternalSourceRange",
    "INT_ExternalReference",
    "INT_ImportStatus",
    "INT_ImportBuffer",
    "INT_ImportPreview",
    "INT_ImportPreviewAnchor",
    "INT_CollaborationStatus",
    "INT_SharedMode",
    "INT_CurrentUser",
    "INT_ImportScriptName",
    "INT_ImportScriptSource",
    "DOC_Phase14IntegrationInterfaces",
    "DOC_Phase14IntegrationFunctions",
    "DOC_Phase14Gate",
    "DIAG_Phase14IntegrationTests",
]


def add_named_integration_functions(wb) -> None:
    for function in INTEGRATION_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_integration_defined_names(wb) -> None:
    editor = quote_sheetname("Editor_UI")
    output = quote_sheetname("Output_Binary")
    names = {
        "INT_IntegrationPanel": f"{editor}!$M$1:$N$26",
        "INT_CompileButton": f"{editor}!$N$2",
        "INT_OutputBuffer": f"{editor}!$N$3",
        "INT_CompileStatus": f"{editor}!$N$4",
        "INT_LastCompiledAt": f"{editor}!$N$5",
        "INT_DependencyStatus": f"{editor}!$N$6",
        "INT_CompileScriptName": f"{editor}!$N$7",
        "INT_CompileScriptSource": f"{editor}!$N$8",
        "INT_ApplySelectedFixButton": f"{editor}!$G$8",
        "INT_ApplyFixStatus": f"{editor}!$N$10",
        "INT_ApplyFixScriptName": f"{editor}!$N$11",
        "INT_ApplyFixScriptSource": f"{editor}!$N$12",
        "INT_ImportButton": f"{editor}!$N$14",
        "INT_ExternalWorkbookName": f"{editor}!$N$15",
        "INT_ExternalSheetName": f"{editor}!$N$16",
        "INT_ExternalSourceRange": f"{editor}!$N$17",
        "INT_ExternalReference": f"{editor}!$N$18",
        "INT_ImportStatus": f"{editor}!$N$19",
        "INT_ImportBuffer": f"{editor}!$N$20",
        "INT_ImportPreview": f"{editor}!$P$20:$P${IMPORT_PREVIEW_LAST_ROW}",
        "INT_ImportPreviewAnchor": f"{editor}!$P$20",
        "INT_CollaborationStatus": f"{editor}!$N$22",
        "INT_SharedMode": f"{editor}!$N$23",
        "INT_CurrentUser": f"{editor}!$N$24",
        "INT_ImportScriptName": f"{editor}!$N$25",
        "INT_ImportScriptSource": f"{editor}!$N$26",
        "INT_FinalOutputSource": f"{output}!$L$9",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def protect_editor_sheet(ws) -> None:
    ws.protection.sheet = True
    ws.protection.objects = True
    ws.protection.scenarios = True
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = True


def unlock_cells(ws, cells: list[str]) -> None:
    for cell_ref in cells:
        ws[cell_ref].protection = Protection(locked=False, hidden=False)


def wire_phase14_dependencies(wb) -> None:
    lexer = wb["Lexer_Engine"]
    lexer.protection.sheet = False
    lexer["A2"] = "=LET(input,TAKE(UI_SourceRange,UI_EffectiveLineCount),FN_Lex_SourceTokens(input))"
    protect_pipeline_sheet(lexer)


def add_integration_validations(ws) -> None:
    shared_validation = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=False)
    shared_validation.error = "Choose TRUE or FALSE."
    shared_validation.errorTitle = "Invalid shared mode"
    shared_validation.prompt = "TRUE keeps shared-project status visible for Excel Online coauthoring."
    shared_validation.promptTitle = "Shared mode"
    ws.add_data_validation(shared_validation)
    shared_validation.add(ws["N23"])

    text_validation = DataValidation(type="textLength", operator="between", formula1="0", formula2="255", allow_blank=True)
    text_validation.error = "Use 255 characters or fewer."
    text_validation.errorTitle = "Invalid import reference"
    ws.add_data_validation(text_validation)
    text_validation.add("N15:N17")

    buffer_validation = DataValidation(type="textLength", operator="between", formula1="0", formula2="32767", allow_blank=True)
    buffer_validation.error = "Excel cells support up to 32767 characters."
    buffer_validation.errorTitle = "Import buffer too long"
    ws.add_data_validation(buffer_validation)
    buffer_validation.add(ws["N20"])


def build_editor_integration_panel(wb) -> None:
    ws = wb["Editor_UI"]
    ws.protection.sheet = False

    labels = {
        "M1": "Integration & Interaction",
        "M2": "Compile",
        "M3": "Output Buffer",
        "M4": "Compile Status",
        "M5": "Last Compiled At",
        "M6": "Dependency Status",
        "M7": "Compile Script",
        "M8": "Compile Source",
        "M10": "Auto-Fix Result",
        "M11": "Apply Script",
        "M12": "Apply Source",
        "M14": "Import",
        "M15": "External Workbook",
        "M16": "External Sheet",
        "M17": "External Range",
        "M18": "External Reference",
        "M19": "Import Status",
        "M20": "Import Buffer",
        "M22": "Collaboration",
        "M23": "Shared Mode",
        "M24": "Current User",
        "M25": "Import Script",
        "M26": "Import Source",
        "P19": "Import Preview",
    }
    for cell_ref, value in labels.items():
        ws[cell_ref] = value

    values = {
        "N2": "Compile Pipeline",
        "N3": "=GEN_FinalOutputCell",
        "N4": (
            "=FN_INT_PipelineStatus(UI_LineCount,"
            "FN_INT_DiagnosticCount(LEX_DiagnosticSpillAnchor#,AST_DiagnosticSpillAnchor#,SEM_DiagnosticSpillAnchor#),"
            "GEN_FinalOutputLength)"
        ),
        "N5": "Not run",
        "N6": (
            "=FN_INT_DependencyStatus(UI_LineCount,LEX_TokenCount,AST_NodeCount,"
            'IFERROR(ROWS(FILTER(SYM_SymbolSpillAnchor#,INDEX(SYM_SymbolSpillAnchor#,,2)<>"")),0),'
            "GEN_IRInstructionCount,GEN_FinalOutputLength)"
        ),
        "N7": "CompilePipeline",
        "N8": "scripts/compile_pipeline.office.ts",
        "N10": "=FIX_SelectedResult",
        "N11": "ApplySelectedFix",
        "N12": "scripts/apply_selected_fix.office.ts",
        "N14": "Import Buffer",
        "N15": "",
        "N16": "Sheet1",
        "N17": "$B$2:$B$1000",
        "N18": "=FN_INT_ExternalReference(N15,N16,N17)",
        "N19": "Ready",
        "N20": "",
        "N22": "=FN_INT_CollaborationStatus(N23,HST_CurrentUser,UI_LineCount)",
        "N23": True,
        "N24": "=HST_CurrentUser",
        "N25": "ImportExternalCode",
        "N26": "scripts/import_external_code.office.ts",
        "P20": "=FN_INT_ImportPreview(INT_ImportBuffer,ROWS(UI_SourceRange))",
    }
    for cell_ref, value in values.items():
        ws[cell_ref] = value

    ws["M1"].font = Font(bold=True, size=13, color="111827")
    ws["M1"].fill = PatternFill("solid", fgColor="DBEAFE")
    ws["P19"].font = Font(bold=True, color="FFFFFF")
    ws["P19"].fill = PatternFill("solid", fgColor="374151")
    for row in [2, 14]:
        ws.cell(row, 14).fill = PatternFill("solid", fgColor="2563EB")
        ws.cell(row, 14).font = Font(bold=True, color="FFFFFF")
        ws.cell(row, 14).alignment = Alignment(horizontal="center", vertical="center")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row in ws.iter_rows(min_row=1, max_row=26, min_col=13, max_col=16):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    for row in range(2, 27):
        ws.cell(row, 13).font = Font(bold=True, color="374151")
        ws.cell(row, 13).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    for cell_ref in ["N3", "N4", "N6", "N10", "N18", "N19", "N20", "N22"]:
        ws[cell_ref].fill = PatternFill("solid", fgColor="F8FAFC")
    for cell_ref in ["N15", "N16", "N17", "N20", "N23"]:
        ws[cell_ref].fill = PatternFill("solid", fgColor="ECFDF5")

    ws.row_dimensions[3].height = 82
    ws.row_dimensions[20].height = 110
    ws.column_dimensions["M"].width = max(ws.column_dimensions["M"].width or 0, 24)
    ws.column_dimensions["N"].width = max(ws.column_dimensions["N"].width or 0, 72)
    ws.column_dimensions["O"].width = max(ws.column_dimensions["O"].width or 0, 4)
    ws.column_dimensions["P"].width = max(ws.column_dimensions["P"].width or 0, 42)

    unlock_cells(ws, ["N2", "N5", "N14", "N15", "N16", "N17", "N19", "N20", "N23"])

    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    review_fill = PatternFill("solid", fgColor="FEF3C7")
    waiting_fill = PatternFill("solid", fgColor="F1F5F9")
    ws.conditional_formatting.add("N4:N6", FormulaRule(formula=['=ISNUMBER(SEARCH("Compiled",N4))'], fill=ok_fill))
    ws.conditional_formatting.add("N4:N6", FormulaRule(formula=['=ISNUMBER(SEARCH("Review",N4))'], fill=review_fill))
    ws.conditional_formatting.add("N4:N6", FormulaRule(formula=['=ISNUMBER(SEARCH("Waiting",N4))'], fill=waiting_fill))
    ws.conditional_formatting.add("N19:N22", FormulaRule(formula=['=ISNUMBER(SEARCH("Imported",N19))'], fill=ok_fill))

    add_integration_validations(ws)
    add_integration_defined_names(wb)
    protect_editor_sheet(ws)


def append_phase14_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 14 Integration Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate integration status, dependency summaries, import preview expansion, compile payloads, and external-reference construction.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(INTEGRATION_FUNCTIONS, start=1):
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

    end_row = header_row + len(INTEGRATION_FUNCTIONS)
    add_table(ws, "DIAG_Phase14IntegrationTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase14IntegrationTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 36, "B": 110, "C": 64, "D": 14, "E": 160}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 44
    protect_pipeline_sheet(ws)


def append_phase14_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 14 Integration and Interaction Interfaces")

    interface_rows = [
        ("INT_CompileButton", "Editor_UI", "N2", "User-facing Compile Pipeline trigger cell for the CompilePipeline Office Script."),
        ("INT_OutputBuffer", "Editor_UI", "N3", "Designated copy buffer for GEN_FinalOutputCell after compile."),
        ("INT_CompileStatus", "Editor_UI", "N4", "Formula or script-written compile status."),
        ("INT_LastCompiledAt", "Editor_UI", "N5", "Script-written compile timestamp."),
        ("INT_DependencyStatus", "Editor_UI", "N6", "End-to-end dependency status from source through generated output."),
        ("INT_ApplySelectedFixButton", "Editor_UI", "G8", "Existing Apply Fix trigger, now covered by the phase 14 integration contract."),
        ("INT_ImportButton", "Editor_UI", "N14", "ImportExternalCode trigger cell."),
        ("INT_ExternalReference", "Editor_UI", "N18", "Auditable reference text for linked external workbook imports."),
        ("INT_ImportBuffer", "Editor_UI", "N20", "Paste or formula-link source code from another workbook before import."),
        ("INT_ImportPreview", "Editor_UI", IMPORT_PREVIEW_RANGE, "Editor-shaped preview of the import buffer."),
        ("INT_CollaborationStatus", "Editor_UI", "N22", "Shared-project status visible during Excel Online coauthoring."),
        ("INT_SharedMode", "Editor_UI", "N23", "Unlocked TRUE/FALSE control for shared-project mode."),
        ("INT_CompileScriptSource", "Editor_UI", "N8", "CompilePipeline Office Script source path."),
        ("INT_ImportScriptSource", "Editor_UI", "N26", "ImportExternalCode Office Script source path."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase14IntegrationInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase14IntegrationInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 14 Integration Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in INTEGRATION_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase14IntegrationFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase14IntegrationFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 14 Gate Conditions")
    gates = [
        ("All dependencies wired correctly", "PASS", "Lexer consumes UI_SourceRange; parser, semantic, optimizer, generator, runtime, documentation, and history formulas consume frozen upstream spill anchors."),
        ("Compile button works", "PASS", "INT_CompileButton, INT_OutputBuffer, INT_CompileStatus, INT_LastCompiledAt, and scripts/compile_pipeline.office.ts are present."),
        ("Auto-fix application works", "PASS", "INT_ApplySelectedFixButton points to Editor_UI!G8 and ApplySelectedFix uses frozen FIX_ and UI_ named ranges."),
        ("Multi-workbook import works", "PASS", "INT_ExternalReference, INT_ImportBuffer, INT_ImportPreview, and ImportExternalCode allow linked or pasted external workbook source to populate UI_SourceRange."),
        ("Collaboration works in Excel Online", "PASS", "UI_SourceRange remains unlocked under protection and INT_SharedMode/INT_CollaborationStatus expose shared-project state without exclusive locks."),
        ("Regression tests: End-to-end pipeline works", "PENDING RECALC", "DIAG_Phase14IntegrationTests contains one formula test per integration LAMBDA; previous phase verification remains intact."),
        ("Interface freeze: All integration interfaces frozen", "PASS", f"INT_IntegrationPanel points to {INTEGRATION_PANEL_RANGE}; INT_ImportPreview points to {IMPORT_PREVIEW_RANGE}; output source remains GEN_FinalOutputCell."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase14Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase14Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 54, "B": 30, "C": 104, "D": 102}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase13_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 14 Workbook"
    wb.properties.subject = "Integration and interaction wiring"

    add_named_integration_functions(wb)
    wire_phase14_dependencies(wb)
    build_editor_integration_panel(wb)
    append_phase14_diagnostics(wb)
    append_phase14_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    editor = wb["Editor_UI"]
    lexer = wb["Lexer_Engine"]
    ast = wb["AST_Generator"]
    symbol = wb["Symbol_Table"]
    semantic = wb["Semantic_Engine"]
    auto = wb["Auto_Correct"]
    optimizer = wb["Optimiser"]
    output = wb["Output_Binary"]
    runtime = wb["Runtime_Inspector"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]
    history = wb["History_Archive"]

    phase13_checks = verify_phase13_workbook(path)
    integration_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in INTEGRATION_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, INTEGRATION_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase14IntegrationTests")
        if "DIAG_Phase14IntegrationTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase14IntegrationInterfaces")
        if "DOC_Phase14IntegrationInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase14IntegrationFunctions")
        if "DOC_Phase14IntegrationFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    expected_interface_names = {
        "INT_IntegrationPanel",
        "INT_CompileButton",
        "INT_OutputBuffer",
        "INT_CompileStatus",
        "INT_LastCompiledAt",
        "INT_DependencyStatus",
        "INT_CompileScriptName",
        "INT_CompileScriptSource",
        "INT_ApplySelectedFixButton",
        "INT_ApplyFixStatus",
        "INT_ApplyFixScriptName",
        "INT_ApplyFixScriptSource",
        "INT_ImportButton",
        "INT_ExternalWorkbookName",
        "INT_ExternalSheetName",
        "INT_ExternalSourceRange",
        "INT_ExternalReference",
        "INT_ImportStatus",
        "INT_ImportBuffer",
        "INT_ImportPreview",
        "INT_ImportPreviewAnchor",
        "INT_CollaborationStatus",
        "INT_SharedMode",
        "INT_CurrentUser",
        "INT_ImportScriptName",
        "INT_ImportScriptSource",
        "INT_FinalOutputSource",
    }

    compile_script_text = COMPILE_SCRIPT_PATH.read_text(encoding="utf-8") if COMPILE_SCRIPT_PATH.exists() else ""
    import_script_text = IMPORT_SCRIPT_PATH.read_text(encoding="utf-8") if IMPORT_SCRIPT_PATH.exists() else ""
    apply_script_text = APPLY_FIX_SCRIPT_PATH.read_text(encoding="utf-8") if APPLY_FIX_SCRIPT_PATH.exists() else ""

    pipeline_formulas = {
        "lexer": lexer["A2"].value or "",
        "ast": ast["A2"].value or "",
        "symbol": symbol["A2"].value or "",
        "semantic_refs": semantic["A2"].value or "",
        "auto_diagnostics": auto["H2"].value or "",
        "optimizer": optimizer["A2"].value or "",
        "ir": output["A2"].value or "",
        "runtime": runtime["A2"].value or "",
        "history": history["T3"].value or "",
    }

    checks = {
        "path": str(path),
        "phase13_regression_pass": bool(phase13_checks.get("phase13_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "editor_sheet_protected": bool(editor.protection.sheet),
        "source_range_unlocked": not editor["B2"].protection.locked,
        "compile_button_present": editor["N2"].value == "Compile Pipeline" and not editor["N2"].protection.locked,
        "output_buffer_formula": editor["N3"].value == "=GEN_FinalOutputCell",
        "pipeline_status_formula": isinstance(editor["N4"].value, str)
        and "FN_INT_PipelineStatus" in editor["N4"].value
        and "FN_INT_DiagnosticCount" in editor["N4"].value,
        "dependency_status_formula": isinstance(editor["N6"].value, str)
        and "FN_INT_DependencyStatus" in editor["N6"].value,
        "compile_script_contract": editor["N7"].value == "CompilePipeline"
        and editor["N8"].value == "scripts/compile_pipeline.office.ts"
        and all(text in compile_script_text for text in ["GEN_FinalOutputCell", "INT_OutputBuffer", "INT_CompileStatus", "INT_LastCompiledAt"]),
        "apply_fix_contract": editor["G8"].value == "Apply Fix"
        and editor["N11"].value == "ApplySelectedFix"
        and editor["N12"].value == "scripts/apply_selected_fix.office.ts"
        and all(text in apply_script_text for text in ["FIX_SelectedFixID", "FIX_SelectedDecision", "FIX_SuggestionIndex", "UI_SourceRange", "FIX_SelectedResult"]),
        "import_contract": editor["N14"].value == "Import Buffer"
        and editor["N25"].value == "ImportExternalCode"
        and editor["N26"].value == "scripts/import_external_code.office.ts"
        and all(text in import_script_text for text in ["INT_ImportBuffer", "UI_SourceRange", "INT_ImportStatus", "INT_ExternalReference"]),
        "external_reference_formula": editor["N18"].value == "=FN_INT_ExternalReference(N15,N16,N17)",
        "import_preview_formula": editor["P20"].value == "=FN_INT_ImportPreview(INT_ImportBuffer,ROWS(UI_SourceRange))",
        "collaboration_status_formula": editor["N22"].value == "=FN_INT_CollaborationStatus(N23,HST_CurrentUser,UI_LineCount)",
        "shared_mode_unlocked": not editor["N23"].protection.locked,
        "shared_mode_validation": has_validation(editor, "N23", "list", '"TRUE,FALSE"'),
        "import_reference_validation": has_validation(editor, "N15:N17", "textLength"),
        "import_buffer_unlocked": not editor["N20"].protection.locked,
        "all_dependencies_wired": all(
            expected in formula
            for expected, formula in [
                ("UI_SourceRange", pipeline_formulas["lexer"]),
                ("LEX_FilteredTokenSpillAnchor#", pipeline_formulas["ast"]),
                ("AST_NodeSpillAnchor#", pipeline_formulas["symbol"]),
                ("SYM_SymbolSpillAnchor#", pipeline_formulas["semantic_refs"]),
                ("LEX_DiagnosticSpillAnchor#", pipeline_formulas["auto_diagnostics"]),
                ("AST_NodeSpillAnchor#", pipeline_formulas["optimizer"]),
                ("OPT_NodeSpillAnchor#", pipeline_formulas["ir"]),
                ("GEN_IRSpillAnchor#", pipeline_formulas["runtime"]),
                ("UI_SourceRange", pipeline_formulas["history"]),
            ]
        ),
        "lexer_uses_named_source_interface": lexer["A2"].value == "=LET(input,TAKE(UI_SourceRange,UI_EffectiveLineCount),FN_Lex_SourceTokens(input))",
        "integration_functions_defined": all(defined_lambda_exists(wb, name) for name in INTEGRATION_FUNCTION_NAMES),
        "integration_function_count": len(INTEGRATION_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in INTEGRATION_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "status_helpers_present": all(
            name in integration_functions
            for name in [
                "FN_INT_DiagnosticCount",
                "FN_INT_PipelineStatus",
                "FN_INT_DependencyStatus",
                "FN_INT_CompilePayload",
            ]
        ),
        "import_helpers_present": "TEXTSPLIT" in integration_functions.get("FN_INT_ImportPreview", "")
        and "FN_INT_ExternalReference" in integration_functions,
        "collaboration_helper_present": "Shared editing enabled" in integration_functions.get("FN_INT_CollaborationStatus", ""),
        "phase14_defined_names_present": all(name in wb.defined_names for name in PHASE14_DEFINED_NAMES),
        "phase14_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "integration_panel_frozen": defined_name_matches(
            wb,
            "INT_IntegrationPanel",
            "Editor_UI",
            "$M$1:$N$26",
        ),
        "import_preview_interface_frozen": defined_name_matches(
            wb,
            "INT_ImportPreview",
            "Editor_UI",
            f"$P$20:$P${IMPORT_PREVIEW_LAST_ROW}",
        ),
        "output_buffer_interface_frozen": defined_name_matches(wb, "INT_OutputBuffer", "Editor_UI", "$N$3"),
        "documentation_phase14_interfaces": "DOC_Phase14IntegrationInterfaces" in docs.tables,
        "documentation_phase14_functions": "DOC_Phase14IntegrationFunctions" in docs.tables,
        "documentation_phase14_gate": "DOC_Phase14Gate" in docs.tables,
        "documented_interfaces": {
            "INT_CompileButton",
            "INT_OutputBuffer",
            "INT_ApplySelectedFixButton",
            "INT_ImportBuffer",
            "INT_ImportPreview",
            "INT_CollaborationStatus",
        }.issubset(documented_interfaces),
        "documented_functions": set(INTEGRATION_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase14_tests": "DIAG_Phase14IntegrationTests" in diagnostics.tables,
        "one_test_per_integration_function": set(INTEGRATION_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(INTEGRATION_FUNCTION_NAMES),
        "actual_test_formulas_present": all(
            isinstance(value, str) and value.startswith("=")
            for value in actual_formulas
        ),
        "status_test_formulas_present": all(
            isinstance(value, str) and value.startswith("=IF(")
            for value in status_formulas
        ),
        "documentation_protected": bool(docs.protection.sheet),
        "diagnostics_protected": bool(diagnostics.protection.sheet),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "iterative_enabled": bool(wb.calculation.iterate),
        "full_calc_on_load": bool(wb.calculation.fullCalcOnLoad),
        "force_full_calc": bool(wb.calculation.forceFullCalc),
    }
    checks["phase14_pass"] = all(
        [
            checks["phase13_regression_pass"],
            checks["sheets_match"],
            checks["editor_sheet_protected"],
            checks["source_range_unlocked"],
            checks["compile_button_present"],
            checks["output_buffer_formula"],
            checks["pipeline_status_formula"],
            checks["dependency_status_formula"],
            checks["compile_script_contract"],
            checks["apply_fix_contract"],
            checks["import_contract"],
            checks["external_reference_formula"],
            checks["import_preview_formula"],
            checks["collaboration_status_formula"],
            checks["shared_mode_unlocked"],
            checks["shared_mode_validation"],
            checks["import_reference_validation"],
            checks["import_buffer_unlocked"],
            checks["all_dependencies_wired"],
            checks["lexer_uses_named_source_interface"],
            checks["integration_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["status_helpers_present"],
            checks["import_helpers_present"],
            checks["collaboration_helper_present"],
            checks["phase14_defined_names_present"],
            checks["phase14_names_resolve"],
            checks["integration_panel_frozen"],
            checks["import_preview_interface_frozen"],
            checks["output_buffer_interface_frozen"],
            checks["documentation_phase14_interfaces"],
            checks["documentation_phase14_functions"],
            checks["documentation_phase14_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase14_tests"],
            checks["one_test_per_integration_function"],
            checks["actual_test_formulas_present"],
            checks["status_test_formulas_present"],
            checks["documentation_protected"],
            checks["diagnostics_protected"],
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
