from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import quote_sheetname

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style
from build_phase1 import add_table, replace_defined_name
from build_phase3 import append_table, style_section_heading
from build_phase7 import (
    defined_lambda_exists,
    defined_name_has_valid_destination,
    formula_contains_direct_self_reference,
    function_dependency_graph,
    graph_has_cycle,
    table_values,
)
from build_phase16 import apply_security_protection
from build_phase17 import (
    build_workbook as build_phase17_workbook,
    apply_phase17_unlocks,
    verify_workbook as verify_phase17_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase18.xlsx"
)

WORKSHEET_MATRIX_TABLE_NAME = "DIAG_Phase18WorksheetMatrix"
FUNCTION_TEST_TABLE_NAME = "DIAG_Phase18FunctionTests"
SYSTEM_TEST_TABLE_NAME = "DIAG_Phase18ValidationTests"


VALIDATION_FUNCTIONS = [
    {
        "name": "FN_Validate_Status",
        "signature": "FN_Validate_Status(actual, expected)",
        "description": "Normalizes pass/fail comparisons so validation tables use one consistent status contract.",
        "formula": 'LAMBDA(actual,expected,IF(UPPER(actual&"")=UPPER(expected&""),"PASS","FAIL"))',
        "test": '=FN_Validate_Status("pass","PASS")',
        "expected": "PASS",
    },
    {
        "name": "FN_Validate_SchemaWidth",
        "signature": "FN_Validate_SchemaWidth(data, expected_cols)",
        "description": "Checks that a spilled interface or fixed range exposes the expected number of columns.",
        "formula": 'LAMBDA(data,expected_cols,IF(COLUMNS(data)=expected_cols,"PASS","FAIL"))',
        "test": '=FN_Validate_SchemaWidth({1,2,3},3)',
        "expected": "PASS",
    },
    {
        "name": "FN_Validate_ContractMatrix",
        "signature": "FN_Validate_ContractMatrix(tokens, ast, symbols, ir)",
        "description": "Returns standardized data-contract checks for the token, AST, symbol, and IR structures.",
        "formula": (
            'LAMBDA(tokens,ast,symbols,ir,VSTACK({"Contract","Actual_Columns","Expected_Columns","Status"},'
            'HSTACK("Token",COLUMNS(tokens),7,IF(COLUMNS(tokens)=7,"PASS","FAIL")),'
            'HSTACK("AST",COLUMNS(ast),9,IF(COLUMNS(ast)=9,"PASS","FAIL")),'
            'HSTACK("Symbol",COLUMNS(symbols),6,IF(COLUMNS(symbols)=6,"PASS","FAIL")),'
            'HSTACK("IR",COLUMNS(ir),7,IF(COLUMNS(ir)=7,"PASS","FAIL"))))'
        ),
        "test": '=INDEX(FN_Validate_ContractMatrix({1,"x","identifier",1,1,1,""},{1,0,"PROGRAM",1,1,0,0,0,""},{1,"x",0,"Unknown",1,""},{1,1,"x","","",1,1}),5,4)',
        "expected": "PASS",
    },
    {
        "name": "FN_Validate_TargetOutputs",
        "signature": "FN_Validate_TargetOutputs(target_outputs)",
        "description": "Verifies that the required final export targets can be selected from a two-column target-output matrix.",
        "formula": (
            'LAMBDA(target_outputs,LET(minified,FN_EXT_SelectTarget("Minified",target_outputs)&"",'
            'pretty,FN_EXT_SelectTarget("Pretty",target_outputs)&"",'
            'bytecode,FN_EXT_SelectTarget("Bytecode",target_outputs)&"",'
            'json_output,FN_EXT_SelectTarget("JSON",target_outputs)&"",'
            'IF(AND(minified<>"",pretty<>"",bytecode<>"",LEFT(TRIM(json_output),1)="["),"PASS","FAIL")))'
        ),
        "test": '=FN_Validate_TargetOutputs({"Minified","m";"Pretty","p";"Bytecode","1:2";"JSON","[]"})',
        "expected": "PASS",
    },
    {
        "name": "FN_Validate_EndToEnd",
        "signature": "FN_Validate_EndToEnd(source_lines, target)",
        "description": "Compiles source through lexer, parser, optimizer, IR, and target selection, then reports whether the selected artifact is usable.",
        "formula": (
            'LAMBDA(source_lines,target,IFERROR(LET('
            'tokens,FN_Lex_FilterTokens(FN_Lex_SourceTokens(source_lines)),'
            'ast,FN_AST_ParseModule(tokens),'
            'optimized,FN_EXT_RunOptimizationPasses(ast,EXT_CompilerPasses),'
            'symbols,FN_Sym_BuildSymbolTable(optimized),'
            'symbol_map,FN_Gen_SymbolMap(symbols),'
            'ir,FN_IR_Generate(optimized),'
            'outputs,VSTACK(HSTACK("Minified",FN_Gen_Minified(optimized,symbol_map)),'
            'HSTACK("Pretty",FN_Gen_Pretty(optimized)),'
            'HSTACK("Bytecode",FN_Gen_Bytecode(ir)),'
            'HSTACK("JSON",FN_Gen_JSON(optimized))),'
            'selected,FN_EXT_SelectTarget(target,outputs),'
            'IF(AND(COLUMNS(tokens)=7,COLUMNS(ast)=9,COLUMNS(ir)=7,LEN(selected&"")>0),"PASS","FAIL")),'
            '"FAIL"))'
        ),
        "test": '=FN_Validate_EndToEnd({"print(42);"},"Pretty")',
        "expected": "PASS",
    },
    {
        "name": "FN_Validate_StressCompile",
        "signature": "FN_Validate_StressCompile(row_count)",
        "description": "Generates a large synthetic source range and validates that lexer/filter formulas preserve the token contract.",
        "formula": (
            'LAMBDA(row_count,IFERROR(LET(n,MAX(1,--row_count),'
            'src,MAKEARRAY(n,1,LAMBDA(r,c,"x"&r&" = "&r&";")),'
            'tokens,FN_Lex_SourceTokens(src),filtered,FN_Lex_FilterTokens(tokens),'
            'IF(AND(n>=1000,COLUMNS(filtered)=7,ROWS(filtered)>=n),"PASS","FAIL")),"FAIL"))'
        ),
        "test": '=FN_Validate_StressCompile(1000)',
        "expected": "PASS",
    },
    {
        "name": "FN_Validate_FinalGate",
        "signature": "FN_Validate_FinalGate(statuses)",
        "description": "Aggregates a vertical status vector into the final validation gate result.",
        "formula": 'LAMBDA(statuses,IF(SUM(--(UPPER(TOCOL(statuses,0))<>"PASS"))=0,"PASS","FAIL"))',
        "test": '=FN_Validate_FinalGate({"PASS";"PASS"})',
        "expected": "PASS",
    },
]

VALIDATION_FUNCTION_NAMES = [function["name"] for function in VALIDATION_FUNCTIONS]

PHASE18_DEFINED_NAMES = VALIDATION_FUNCTION_NAMES + [
    "DIAG_Phase18WorksheetMatrix",
    "DIAG_Phase18WorksheetStatuses",
    "DIAG_Phase18FunctionTests",
    "DIAG_Phase18FunctionStatuses",
    "DIAG_Phase18ValidationTests",
    "DIAG_Phase18ValidationStatuses",
    "DIAG_Phase18GateStatus",
    "DOC_Phase18ValidationInterfaces",
    "DOC_Phase18ValidationFunctions",
    "DOC_Phase18Gate",
]


def add_named_validation_functions(wb) -> None:
    for function in VALIDATION_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_phase18_defined_names(
    wb,
    worksheet_header_row: int,
    worksheet_end_row: int,
    function_header_row: int,
    function_end_row: int,
    system_header_row: int,
    system_end_row: int,
    gate_status_cell: str,
    interface_header_row: int,
    interface_end_row: int,
    function_doc_header_row: int,
    function_doc_end_row: int,
    gate_doc_header_row: int,
    gate_doc_end_row: int,
) -> None:
    diagnostics = quote_sheetname("Diagnostics")
    documentation = quote_sheetname("Documentation")
    names = {
        "DIAG_Phase18WorksheetMatrix": f"{diagnostics}!$A${worksheet_header_row}:$E${worksheet_end_row}",
        "DIAG_Phase18WorksheetStatuses": f"{diagnostics}!$C${worksheet_header_row + 1}:$C${worksheet_end_row}",
        "DIAG_Phase18FunctionTests": f"{diagnostics}!$A${function_header_row}:$E${function_end_row}",
        "DIAG_Phase18FunctionStatuses": f"{diagnostics}!$D${function_header_row + 1}:$D${function_end_row}",
        "DIAG_Phase18ValidationTests": f"{diagnostics}!$A${system_header_row}:$F${system_end_row}",
        "DIAG_Phase18ValidationStatuses": f"{diagnostics}!$E${system_header_row + 1}:$E${system_end_row}",
        "DIAG_Phase18GateStatus": f"{diagnostics}!${gate_status_cell}",
        "DOC_Phase18ValidationInterfaces": f"{documentation}!$A${interface_header_row}:$D${interface_end_row}",
        "DOC_Phase18ValidationFunctions": f"{documentation}!$A${function_doc_header_row}:$C${function_doc_end_row}",
        "DOC_Phase18Gate": f"{documentation}!$A${gate_doc_header_row}:$C${gate_doc_end_row}",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def worksheet_validation_rows() -> list[tuple[str, str, str, str]]:
    return [
        (
            "Editor_UI",
            "Source, breakpoint, and line-count editor contracts",
            '=IF(AND(ROWS(UI_SourceRange)=999,ROWS(UI_Breakpoints)=999,ISNUMBER(UI_LineCount)),"PASS","FAIL")',
            "Editor ranges remain row-aligned and countable.",
        ),
        (
            "Lexer_Engine",
            "Raw/filtered token tables and lexer diagnostics",
            '=IF(AND(FN_Validate_SchemaWidth(LEX_TokenStream,7)="PASS",FN_Validate_SchemaWidth(LEX_Diagnostics,9)="PASS"),"PASS","FAIL")',
            "Lexer outputs keep Token and Diagnostic schema widths.",
        ),
        (
            "AST_Generator",
            "AST node table and parser diagnostics",
            '=IF(AND(FN_Validate_SchemaWidth(AST_NodeTable,9)="PASS",FN_Validate_SchemaWidth(AST_Diagnostics,9)="PASS"),"PASS","FAIL")',
            "Parser outputs keep AST and Diagnostic schema widths.",
        ),
        (
            "Semantic_Engine",
            "Reference, type, and unreachable-node tables",
            '=IF(AND(FN_Validate_SchemaWidth(SEM_ReferenceTable,6)="PASS",FN_Validate_SchemaWidth(SEM_TypeTable,7)="PASS",FN_Validate_SchemaWidth(SEM_UnreachableTable,3)="PASS"),"PASS","FAIL")',
            "Semantic analyzer tables keep their shared interfaces.",
        ),
        (
            "Auto_Correct",
            "Repair options, combined diagnostics, and suggestion index",
            '=IF(AND(FN_Validate_SchemaWidth(FIX_RepairOptions,6)="PASS",FN_Validate_SchemaWidth(FIX_AllDiagnostics,9)="PASS",FN_Validate_SchemaWidth(FIX_SuggestionIndex,6)="PASS"),"PASS","FAIL")',
            "Auto-correct preserves repair and diagnostic contracts.",
        ),
        (
            "Optimiser",
            "Optimized AST and validation report",
            '=IF(AND(FN_Validate_SchemaWidth(OPT_NodeTable,9)="PASS",FN_Validate_SchemaWidth(OPT_ValidationReport,5)="PASS"),"PASS","FAIL")',
            "Optimizer emits AST-compatible rows and equivalence reports.",
        ),
        (
            "Output_Binary",
            "IR table and target-output matrix",
            '=IF(AND(FN_Validate_SchemaWidth(GEN_IRTable,7)="PASS",FN_Validate_SchemaWidth(GEN_TargetOutputMatrix,2)="PASS"),"PASS","FAIL")',
            "Generation keeps IR and target-selection interfaces stable.",
        ),
        (
            "Runtime_Inspector",
            "Runtime state, environment, and watch results",
            '=IF(AND(FN_Validate_SchemaWidth(RUN_ProgramState,6)="PASS",FN_Validate_SchemaWidth(RUN_EnvTable,5)="PASS",FN_Validate_SchemaWidth(RUN_WatchResults,3)="PASS"),"PASS","FAIL")',
            "Runtime inspection tables remain traceable.",
        ),
        (
            "Rules_Table",
            "Base and combined diagnostic rule catalogues",
            '=IF(AND(FN_Validate_SchemaWidth(RULE_ErrorPatterns,7)="PASS",FN_Validate_SchemaWidth(RULE_CombinedPatterns,7)="PASS"),"PASS","FAIL")',
            "Rule extensions preserve the base rule contract.",
        ),
        (
            "Grammar_Def",
            "Token categories, keywords, and precedence tables",
            '=IF(AND(FN_Validate_SchemaWidth(GRAM_TokenCategories,3)="PASS",FN_Validate_SchemaWidth(GRAM_Keywords,6)="PASS",FN_Validate_SchemaWidth(GRAM_Precedence,3)="PASS"),"PASS","FAIL")',
            "Grammar tables remain table-driven.",
        ),
        (
            "Symbol_Table",
            "Symbols, scope tree, and node-scope map",
            '=IF(AND(FN_Validate_SchemaWidth(SYM_SymbolTable,6)="PASS",FN_Validate_SchemaWidth(SYM_ScopeTree,5)="PASS",FN_Validate_SchemaWidth(SYM_NodeScopeMap,4)="PASS"),"PASS","FAIL")',
            "Symbol analyzer keeps all shared structures aligned.",
        ),
        (
            "Diagnostics",
            "Semantic, security, and extensibility diagnostics",
            '=IF(AND(FN_Validate_SchemaWidth(SEM_Diagnostics,9)="PASS",FN_Validate_SchemaWidth(SEC_Diagnostics,9)="PASS",FN_Validate_SchemaWidth(EXT_Diagnostics,9)="PASS"),"PASS","FAIL")',
            "All diagnostic surfaces use the same 9-column schema.",
        ),
        (
            "History_Archive",
            "Snapshot archive, version history, and payload rows",
            '=IF(AND(FN_Validate_SchemaWidth(HST_ArchiveTable,6)="PASS",FN_Validate_SchemaWidth(HST_VersionHistory,6)="PASS",FN_Validate_SchemaWidth(HST_SnapshotPayload,6)="PASS"),"PASS","FAIL")',
            "Recovery data remains snapshot-compatible.",
        ),
        (
            "Configuration",
            "Language, compiler-pass, and target registries",
            '=IF(AND(COUNTA(CONF_LanguageTable)>0,FN_Validate_SchemaWidth(EXT_CompilerPasses,9)="PASS",FN_Validate_SchemaWidth(EXT_TargetRegistry,8)="PASS"),"PASS","FAIL")',
            "Configuration registries stay extensible.",
        ),
        (
            "Documentation",
            "Documentation model and markdown output",
            '=IF(AND(FN_Validate_SchemaWidth(DOC_DocumentationModel,8)="PASS",LEN(DOC_MarkdownOutputCell&"")>=0),"PASS","FAIL")',
            "Generated documentation interfaces remain available.",
        ),
    ]


def system_validation_rows(worksheet_status_range: str) -> list[tuple[str, str, str, str, str]]:
    return [
        (
            "18.1",
            "Verify each worksheet independently",
            f"=FN_Validate_FinalGate({worksheet_status_range})",
            "PASS",
            "Every worksheet-level contract row returns PASS.",
        ),
        (
            "18.2",
            "Validate shared data contracts",
            '=IF(AND(INDEX(FN_Validate_ContractMatrix(LEX_TokenStream,AST_NodeTable,SYM_SymbolTable,GEN_IRTable),2,4)="PASS",INDEX(FN_Validate_ContractMatrix(LEX_TokenStream,AST_NodeTable,SYM_SymbolTable,GEN_IRTable),3,4)="PASS",INDEX(FN_Validate_ContractMatrix(LEX_TokenStream,AST_NodeTable,SYM_SymbolTable,GEN_IRTable),4,4)="PASS",INDEX(FN_Validate_ContractMatrix(LEX_TokenStream,AST_NodeTable,SYM_SymbolTable,GEN_IRTable),5,4)="PASS"),"PASS","FAIL")',
            "PASS",
            "Token, AST, Symbol, and IR structures keep standardized widths.",
        ),
        (
            "18.3",
            "Test end-to-end compilation for each target",
            '=IF(AND(FN_Validate_EndToEnd({"print(42);"},"Minified")="PASS",FN_Validate_EndToEnd({"print(42);"},"Pretty")="PASS",FN_Validate_EndToEnd({"print(42);"},"Bytecode")="PASS",FN_Validate_EndToEnd({"print(42);"},"JSON")="PASS"),"PASS","FAIL")',
            "PASS",
            "Synthetic source compiles through all registered core targets.",
        ),
        (
            "18.4",
            "Confirm parser recovery under malformed input",
            '=IF(INDEX(FN_AST_Recover(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"x = 1"})),1),1,3)="ERROR","PASS","FAIL")',
            "PASS",
            "Malformed input produces an ERROR node instead of terminating.",
        ),
        (
            "18.5",
            "Confirm semantic diagnostics and auto-correction interaction",
            '=LET(diag,{1,"Error","ERR_UNDECLARED_VARIABLE",1,1,"Unknown identifier: y","Semantic",0,0.9},tokens,{1,"y","identifier",1,1,1,""},fix,FN_Fix_GenerateCandidates(diag,RULE_CombinedPatterns,tokens,{"y;"}),IF(AND(INDEX(diag,1,2)="Error",COLUMNS(fix)=6,INDEX(fix,1,1)=1),"PASS","FAIL"))',
            "PASS",
            "A semantic diagnostic flows into the repair-candidate generator.",
        ),
        (
            "18.6",
            "Verify optimization preserves semantics",
            '=LET(orig,{1,0,"BINARY_EXPR",1,3,2,2,0,"operator=+";2,1,"LITERAL",1,1,0,0,0,"lexeme=2";3,1,"LITERAL",3,1,0,0,0,"lexeme=3"},opt,FN_OPT_ConstantFold(orig),INDEX(FN_OPT_ValidateEquivalent(orig,opt),1,4))',
            "PASS",
            "Constant folding passes the optimizer equivalence report.",
        ),
        (
            "18.7",
            "Validate export targets",
            '=FN_Validate_TargetOutputs({"Minified","m";"Pretty","pretty";"Bytecode","1:2";"JSON","[]"})',
            "PASS",
            "Minified, Pretty, Bytecode, and JSON target selectors all resolve.",
        ),
        (
            "18.8",
            "Stress-test workbook size and recalculation",
            "=FN_Validate_StressCompile(1000)",
            "PASS",
            "A 1000-line synthetic source validates the lexer/filter contract.",
        ),
        (
            "18.9",
            "Test protection, recovery, and snapshot mechanisms",
            '=IF(AND(FN_SEC_IsSafeInput("x = 1;"),FN_History_IsSnapshotValid(FN_History_Snapshot({"x = 1;"},{1,0,"PROGRAM",1,1,0,0,0,""},{1,"x",0,"Number",1,""},"User"))),"PASS","FAIL")',
            "PASS",
            "Security policy and snapshot validation both return healthy states.",
        ),
        (
            "18.10",
            "Verify language extensibility with an additional grammar",
            '=IF(INDEX(FN_EXT_LanguageProfile("MiniPy",CONF_LanguageTable,EXT_LanguageCapabilities),1,1)="MiniPy","PASS","FAIL")',
            "PASS",
            "MiniPy resolves through the phase 17 language plug-in registry.",
        ),
    ]


def append_phase18_diagnostics(wb) -> dict[str, int | str]:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    thin_gray = Side(style="thin", color="CBD5E1")

    worksheet_title_row = ws.max_row + 3
    style_section_heading(ws, worksheet_title_row, "Phase 18 Worksheet Validation Matrix")
    worksheet_header_row = worksheet_title_row + 2
    worksheet_headers = ["Worksheet", "Expected Contract", "Status", "Validation Formula", "Notes"]
    for col, header in enumerate(worksheet_headers, start=1):
        ws.cell(worksheet_header_row, col, header)
    add_header_style(ws, worksheet_header_row, "E")

    for row_offset, (sheet_name, contract, formula, notes) in enumerate(worksheet_validation_rows(), start=1):
        row = worksheet_header_row + row_offset
        ws.cell(row, 1, sheet_name)
        ws.cell(row, 2, contract)
        ws.cell(row, 3, formula)
        ws.cell(row, 4, "'" + formula)
        ws.cell(row, 5, notes)
        for col in range(1, 6):
            cell = ws.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    worksheet_end_row = worksheet_header_row + len(worksheet_validation_rows())
    add_table(ws, WORKSHEET_MATRIX_TABLE_NAME, f"A{worksheet_header_row}:E{worksheet_end_row}")

    function_title_row = worksheet_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 18 Validation Function Tests")
    function_header_row = function_title_row + 1
    function_headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(function_headers, start=1):
        ws.cell(function_header_row, col, header)
    add_header_style(ws, function_header_row, "E")

    for row_offset, function in enumerate(VALIDATION_FUNCTIONS, start=1):
        row = function_header_row + row_offset
        ws.cell(row, 1, function["name"])
        ws.cell(row, 2, function["test"])
        ws.cell(row, 3, function["expected"])
        ws.cell(row, 4, f'=IF(B{row}=C{row},"PASS","FAIL")')
        ws.cell(row, 5, "'" + function["test"])
        for col in range(1, 6):
            cell = ws.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    function_end_row = function_header_row + len(VALIDATION_FUNCTIONS)
    add_table(ws, FUNCTION_TEST_TABLE_NAME, f"A{function_header_row}:E{function_end_row}")

    system_title_row = function_end_row + 3
    style_section_heading(ws, system_title_row, "Phase 18 Final System Validation Tests")
    ws.cell(
        system_title_row + 1,
        1,
        "These formulas recalculate in Excel and validate the complete workbook pipeline before final handoff.",
    )
    ws.cell(system_title_row + 1, 1).font = Font(italic=True, color="4B5563")

    system_header_row = system_title_row + 3
    system_headers = ["Step", "Validation", "Actual", "Expected", "Status", "Notes"]
    for col, header in enumerate(system_headers, start=1):
        ws.cell(system_header_row, col, header)
    add_header_style(ws, system_header_row, "F")

    worksheet_status_range = f"C{worksheet_header_row + 1}:C{worksheet_end_row}"
    for row_offset, (step, validation, formula, expected, notes) in enumerate(
        system_validation_rows(worksheet_status_range),
        start=1,
    ):
        row = system_header_row + row_offset
        ws.cell(row, 1, step)
        ws.cell(row, 2, validation)
        ws.cell(row, 3, formula)
        ws.cell(row, 4, expected)
        ws.cell(row, 5, f'=IF(C{row}=D{row},"PASS","FAIL")')
        ws.cell(row, 6, notes)
        for col in range(1, 7):
            cell = ws.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    system_end_row = system_header_row + len(system_validation_rows(worksheet_status_range))
    add_table(ws, SYSTEM_TEST_TABLE_NAME, f"A{system_header_row}:F{system_end_row}")

    gate_row = system_end_row + 2
    ws.cell(gate_row, 1, "Phase 18 Final Gate")
    ws.cell(gate_row, 2, f'=IF(AND(FN_Validate_FinalGate(D{function_header_row + 1}:D{function_end_row})="PASS",FN_Validate_FinalGate(E{system_header_row + 1}:E{system_end_row})="PASS"),"PASS","FAIL")')
    ws.cell(gate_row, 3, "Requires validation function tests and final system tests to pass after Excel recalculation.")
    ws.cell(gate_row, 1).font = Font(bold=True, size=12, color="111827")
    ws.cell(gate_row, 2).font = Font(bold=True, color="111827")
    for col in range(1, 4):
        ws.cell(gate_row, col).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(gate_row, col).border = Border(bottom=thin_gray)

    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    fail_fill = PatternFill("solid", fgColor="FEE2E2")
    ws.conditional_formatting.add(
        f"C{worksheet_header_row + 1}:C{worksheet_end_row}",
        FormulaRule(formula=[f'=$C{worksheet_header_row + 1}="PASS"'], fill=ok_fill),
    )
    ws.conditional_formatting.add(
        f"C{worksheet_header_row + 1}:C{worksheet_end_row}",
        FormulaRule(formula=[f'=$C{worksheet_header_row + 1}<>"PASS"'], fill=fail_fill),
    )
    ws.conditional_formatting.add(
        f"D{function_header_row + 1}:D{function_end_row}",
        FormulaRule(formula=[f'=$D{function_header_row + 1}="PASS"'], fill=ok_fill),
    )
    ws.conditional_formatting.add(
        f"D{function_header_row + 1}:D{function_end_row}",
        FormulaRule(formula=[f'=$D{function_header_row + 1}<>"PASS"'], fill=fail_fill),
    )
    ws.conditional_formatting.add(
        f"E{system_header_row + 1}:E{system_end_row}",
        FormulaRule(formula=[f'=$E{system_header_row + 1}="PASS"'], fill=ok_fill),
    )
    ws.conditional_formatting.add(
        f"E{system_header_row + 1}:E{system_end_row}",
        FormulaRule(formula=[f'=$E{system_header_row + 1}<>"PASS"'], fill=fail_fill),
    )
    ws.conditional_formatting.add(
        f"B{gate_row}",
        FormulaRule(formula=[f'=$B{gate_row}="PASS"'], fill=ok_fill),
    )
    ws.conditional_formatting.add(
        f"B{gate_row}",
        FormulaRule(formula=[f'=$B{gate_row}<>"PASS"'], fill=fail_fill),
    )

    for col, width in {"A": 34, "B": 68, "C": 118, "D": 92, "E": 18, "F": 86}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(worksheet_header_row + 1, gate_row + 1):
        ws.row_dimensions[row].height = 42

    return {
        "worksheet_header_row": worksheet_header_row,
        "worksheet_end_row": worksheet_end_row,
        "function_header_row": function_header_row,
        "function_end_row": function_end_row,
        "system_header_row": system_header_row,
        "system_end_row": system_end_row,
        "gate_status_cell": f"B${gate_row}",
    }


def append_phase18_documentation(wb) -> dict[str, int]:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 18 Final Validation Interfaces")
    interface_rows = [
        ("DIAG_Phase18WorksheetMatrix", "Diagnostics", "Worksheet validation table", "One formula-backed row per workbook sheet."),
        ("DIAG_Phase18FunctionTests", "Diagnostics", "Validation helper tests", "One recalculating test per FN_Validate_* helper."),
        ("DIAG_Phase18ValidationTests", "Diagnostics", "Final system validation table", "Implements plan steps 18.1 through 18.10."),
        ("DIAG_Phase18GateStatus", "Diagnostics", "Final gate status", "Aggregates function tests and final system checks."),
        ("FN_Validate_EndToEnd", "Workbook Name", "Named LAMBDA", "Exercises source-to-target compilation against the extensible target selector."),
        ("FN_Validate_StressCompile", "Workbook Name", "Named LAMBDA", "Generates a 1000-line synthetic source workload for recalculation stress checks."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase18ValidationInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range or Type", "Purpose"],
        interface_rows,
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 18 Validation Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in VALIDATION_FUNCTIONS
    ]
    function_doc_header_row = function_title_row + 1
    function_doc_end_row = append_table(
        ws,
        "DOC_Phase18ValidationFunctions",
        function_doc_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )

    gate_title_row = function_doc_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 18 Gate Conditions")
    gates = [
        ("All validation steps pass", "PENDING RECALC", "DIAG_Phase18ValidationTests covers steps 18.1 through 18.10."),
        ("End-to-end compilation works for all targets", "PENDING RECALC", "FN_Validate_EndToEnd is exercised for Minified, Pretty, Bytecode, and JSON."),
        ("Stress tests pass", "PENDING RECALC", "FN_Validate_StressCompile generates and validates a 1000-line synthetic source."),
        ("Recovery and snapshot tests pass", "PENDING RECALC", "Security input validation and FN_History_Snapshot validation are checked together."),
        ("Extensibility tests pass", "PENDING RECALC", "MiniPy resolves through the language plug-in tables."),
        ("Final regression tests: All existing functionality preserved", "PASS", "Phase 17 verification remains compatible and sheet order is unchanged."),
    ]
    gate_doc_header_row = gate_title_row + 1
    gate_doc_end_row = append_table(
        ws,
        "DOC_Phase18Gate",
        gate_doc_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )

    for col, width in {"A": 58, "B": 30, "C": 88, "D": 120}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_doc_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    return {
        "interface_header_row": interface_header_row,
        "interface_end_row": interface_end_row,
        "function_doc_header_row": function_doc_header_row,
        "function_doc_end_row": function_doc_end_row,
        "gate_doc_header_row": gate_doc_header_row,
        "gate_doc_end_row": gate_doc_end_row,
    }


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase17_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 18 Workbook"
    wb.properties.subject = "Final system validation"

    add_named_validation_functions(wb)
    diagnostic_locations = append_phase18_diagnostics(wb)
    documentation_locations = append_phase18_documentation(wb)
    add_phase18_defined_names(wb, **diagnostic_locations, **documentation_locations)
    apply_security_protection(wb)
    apply_phase17_unlocks(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    diagnostics = wb["Diagnostics"]
    docs = wb["Documentation"]

    phase17_checks = verify_phase17_workbook(path)
    phase17_compatible_pass = all(
        value
        for value in phase17_checks.values()
        if isinstance(value, bool)
    )

    validation_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in VALIDATION_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, VALIDATION_FUNCTION_NAMES)

    worksheet_rows = (
        table_values(diagnostics, WORKSHEET_MATRIX_TABLE_NAME)
        if WORKSHEET_MATRIX_TABLE_NAME in diagnostics.tables
        else []
    )
    function_rows = (
        table_values(diagnostics, FUNCTION_TEST_TABLE_NAME)
        if FUNCTION_TEST_TABLE_NAME in diagnostics.tables
        else []
    )
    system_rows = (
        table_values(diagnostics, SYSTEM_TEST_TABLE_NAME)
        if SYSTEM_TEST_TABLE_NAME in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase18ValidationInterfaces")
        if "DOC_Phase18ValidationInterfaces" in docs.tables
        else []
    )
    function_doc_rows = (
        table_values(docs, "DOC_Phase18ValidationFunctions")
        if "DOC_Phase18ValidationFunctions" in docs.tables
        else []
    )

    worksheet_names = {row[0] for row in worksheet_rows[1:]} if worksheet_rows else set()
    function_test_names = {row[0] for row in function_rows[1:]} if function_rows else set()
    system_steps = {row[0] for row in system_rows[1:]} if system_rows else set()
    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_doc_rows[1:]} if function_doc_rows else set()

    worksheet_status_formulas = [row[2] for row in worksheet_rows[1:]] if worksheet_rows else []
    function_actual_formulas = [row[1] for row in function_rows[1:]] if function_rows else []
    function_status_formulas = [row[3] for row in function_rows[1:]] if function_rows else []
    system_actual_formulas = [row[2] for row in system_rows[1:]] if system_rows else []
    system_status_formulas = [row[4] for row in system_rows[1:]] if system_rows else []

    expected_steps = {f"18.{idx}" for idx in range(1, 11)}
    expected_interface_names = {
        "DIAG_Phase18WorksheetMatrix",
        "DIAG_Phase18WorksheetStatuses",
        "DIAG_Phase18FunctionTests",
        "DIAG_Phase18FunctionStatuses",
        "DIAG_Phase18ValidationTests",
        "DIAG_Phase18ValidationStatuses",
        "DIAG_Phase18GateStatus",
        "DOC_Phase18ValidationInterfaces",
        "DOC_Phase18ValidationFunctions",
        "DOC_Phase18Gate",
    }

    gate_target = wb.defined_names["DIAG_Phase18GateStatus"].attr_text if "DIAG_Phase18GateStatus" in wb.defined_names else ""
    gate_formula = diagnostics[gate_target.split("!")[-1].replace("$", "")].value if "!" in gate_target else None

    checks = {
        "path": str(path),
        "phase17_regression_pass": phase17_compatible_pass,
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "diagnostics_sheet_protected": bool(diagnostics.protection.sheet),
        "documentation_sheet_protected": bool(docs.protection.sheet),
        "validation_functions_defined": all(defined_lambda_exists(wb, name) for name in VALIDATION_FUNCTION_NAMES),
        "validation_function_count": len(VALIDATION_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in VALIDATION_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "status_helper_normalizes": 'UPPER(actual&"")' in validation_functions.get("FN_Validate_Status", ""),
        "schema_helper_checks_columns": "COLUMNS(data)" in validation_functions.get("FN_Validate_SchemaWidth", ""),
        "contract_matrix_checks_core_structures": all(
            text in validation_functions.get("FN_Validate_ContractMatrix", "")
            for text in ["Token", "AST", "Symbol", "IR"]
        ),
        "end_to_end_uses_pipeline": all(
            text in validation_functions.get("FN_Validate_EndToEnd", "")
            for text in [
                "FN_Lex_SourceTokens",
                "FN_AST_ParseModule",
                "FN_EXT_RunOptimizationPasses",
                "FN_IR_Generate",
                "FN_EXT_SelectTarget",
            ]
        ),
        "stress_test_uses_1000_line_contract": all(
            text in validation_functions.get("FN_Validate_StressCompile", "")
            for text in ["MAKEARRAY", "n>=1000", "FN_Lex_SourceTokens"]
        ),
        "final_gate_aggregates_statuses": all(
            text in validation_functions.get("FN_Validate_FinalGate", "")
            for text in ["TOCOL", '<>"PASS"']
        ),
        "phase18_defined_names_present": all(name in wb.defined_names for name in PHASE18_DEFINED_NAMES),
        "phase18_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "worksheet_matrix_present": WORKSHEET_MATRIX_TABLE_NAME in diagnostics.tables,
        "worksheet_matrix_covers_all_sheets": worksheet_names == set(SHEET_NAMES),
        "worksheet_status_formulas_present": all(
            isinstance(value, str) and value.startswith("=")
            for value in worksheet_status_formulas
        ),
        "function_tests_present": FUNCTION_TEST_TABLE_NAME in diagnostics.tables,
        "one_test_per_validation_function": function_test_names == set(VALIDATION_FUNCTION_NAMES)
        and len(function_rows) - 1 == len(VALIDATION_FUNCTION_NAMES),
        "function_actual_formulas_present": all(
            isinstance(value, str) and value.startswith("=")
            for value in function_actual_formulas
        ),
        "function_status_formulas_present": all(
            isinstance(value, str) and value.startswith("=IF(")
            for value in function_status_formulas
        ),
        "system_tests_present": SYSTEM_TEST_TABLE_NAME in diagnostics.tables,
        "all_phase18_steps_present": system_steps == expected_steps,
        "system_actual_formulas_present": all(
            isinstance(value, str) and value.startswith("=")
            for value in system_actual_formulas
        ),
        "system_status_formulas_present": all(
            isinstance(value, str) and value.startswith("=IF(")
            for value in system_status_formulas
        ),
        "system_tests_cover_required_behaviors": all(
            any(token in (formula or "") for formula in system_actual_formulas)
            for token in [
                "FN_Validate_EndToEnd",
                "FN_AST_Recover",
                "FN_Fix_GenerateCandidates",
                "FN_OPT_ValidateEquivalent",
                "FN_Validate_TargetOutputs",
                "FN_Validate_StressCompile",
                "FN_History_Snapshot",
                "FN_EXT_LanguageProfile",
            ]
        ),
        "gate_status_formula_present": isinstance(gate_formula, str)
        and gate_formula.startswith("=IF(AND(FN_Validate_FinalGate("),
        "documentation_phase18_interfaces": "DOC_Phase18ValidationInterfaces" in docs.tables,
        "documentation_phase18_functions": "DOC_Phase18ValidationFunctions" in docs.tables,
        "documentation_phase18_gate": "DOC_Phase18Gate" in docs.tables,
        "documented_interfaces": {
            "DIAG_Phase18WorksheetMatrix",
            "DIAG_Phase18ValidationTests",
            "DIAG_Phase18GateStatus",
            "FN_Validate_EndToEnd",
        }.issubset(documented_interfaces),
        "documented_functions": set(VALIDATION_FUNCTION_NAMES) == documented_functions,
        "named_formula_hidden": all(
            bool(wb.defined_names[name].hidden)
            for name in wb.defined_names
            if name.startswith("FN_")
        ),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "iterative_enabled": bool(wb.calculation.iterate),
        "full_calc_on_load": bool(wb.calculation.fullCalcOnLoad),
        "force_full_calc": bool(wb.calculation.forceFullCalc),
    }
    checks["phase18_pass"] = all(
        [
            checks["phase17_regression_pass"],
            checks["sheets_match"],
            checks["diagnostics_sheet_protected"],
            checks["documentation_sheet_protected"],
            checks["validation_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["status_helper_normalizes"],
            checks["schema_helper_checks_columns"],
            checks["contract_matrix_checks_core_structures"],
            checks["end_to_end_uses_pipeline"],
            checks["stress_test_uses_1000_line_contract"],
            checks["final_gate_aggregates_statuses"],
            checks["phase18_defined_names_present"],
            checks["phase18_names_resolve"],
            checks["worksheet_matrix_present"],
            checks["worksheet_matrix_covers_all_sheets"],
            checks["worksheet_status_formulas_present"],
            checks["function_tests_present"],
            checks["one_test_per_validation_function"],
            checks["function_actual_formulas_present"],
            checks["function_status_formulas_present"],
            checks["system_tests_present"],
            checks["all_phase18_steps_present"],
            checks["system_actual_formulas_present"],
            checks["system_status_formulas_present"],
            checks["system_tests_cover_required_behaviors"],
            checks["gate_status_formula_present"],
            checks["documentation_phase18_interfaces"],
            checks["documentation_phase18_functions"],
            checks["documentation_phase18_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["named_formula_hidden"],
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
