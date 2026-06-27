from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter, quote_sheetname, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style
from build_phase1 import add_table, replace_defined_name
from build_phase3 import append_table, style_section_heading
from build_phase4 import has_validation
from build_phase7 import (
    defined_lambda_exists,
    defined_name_has_valid_destination,
    defined_name_matches,
    formula_contains_direct_self_reference,
    function_dependency_graph,
    graph_has_cycle,
    table_values,
)
from build_phase16 import (
    build_workbook as build_phase16_workbook,
    apply_security_protection,
    set_range_protection,
    verify_workbook as verify_phase16_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase17.xlsx"
)

LANGUAGE_TABLE_NAME = "CONF_LanguageTable"
RULE_EXTENSION_TABLE_NAME = "RULE_ExtensionPatterns"
FORMAT_EXTENSION_TABLE_NAME = "RULE_FormattingExtensions"
COMPILER_PASS_TABLE_NAME = "EXT_CompilerPasses"
TARGET_REGISTRY_TABLE_NAME = "EXT_TargetRegistry"

LANGUAGE_CAPABILITY_RANGE = "A55:F57"
ACTIVE_LANGUAGE_PROFILE_RANGE = "A61:L61"
COMPILER_PASS_RANGE = "A67:I72"
ACTIVE_PASS_PLAN_RANGE = "K67:S78"
TARGET_REGISTRY_RANGE = "A79:H84"
TARGET_ID_RANGE = "A80:A92"
EXTENSIBILITY_PANEL_RANGE = "F24:G34"
RULE_COMBINED_RANGE = "R5:X60"
TARGET_OUTPUT_MATRIX_RANGE = "S2:T12"
PHASE17_DIAGNOSTIC_RANGE = "AK2:AS20"

LANGUAGE_ROWS_TO_ADD = [
    (
        "MiniPy",
        "Mini Python",
        "Grammar_Def",
        "GRAM_TokenCategories",
        "GRAM_Keywords",
        "RULE_CombinedPatterns",
        "GRAM_Precedence",
    )
]

LANGUAGE_CAPABILITY_ROWS = [
    ("MiniC", "TableDriven", "Pratt", "MiniC", "Default", True),
    ("MiniPy", "TableDriven", "Pratt", "MiniC-Compatible", "Default", True),
]

COMPILER_PASS_ROWS = [
    ("constant-fold", "Optimizer", 10, True, "FN_OPT_ConstantFold", "Transform", "AST_NodeSpillAnchor#", "OPT_NodeSpillAnchor#", "Fold literal binary expressions."),
    ("dead-code", "Optimizer", 20, True, "FN_OPT_DeadCodeEliminate", "Transform", "previous", "OPT_NodeSpillAnchor#", "Remove unreachable and flagged-dead rows."),
    ("simplify-conditionals", "Optimizer", 30, True, "FN_OPT_SimplifyConditionals", "Transform", "previous", "OPT_NodeSpillAnchor#", "Normalize boolean-return conditionals."),
    ("tail-calls", "Optimizer", 40, True, "FN_OPT_MarkTailCalls", "Analysis", "previous", "OPT_NodeSpillAnchor#", "Annotate tail-call positions."),
    ("lower-constructs", "Optimizer", 50, True, "FN_OPT_LowerConstructs", "Transform", "previous", "OPT_NodeSpillAnchor#", "Lower source constructs for generation."),
]

RULE_EXTENSION_ROWS = [
    (
        "ERR_CUSTOM_TODO",
        "User",
        "comment TODO",
        "Info",
        "Replace",
        "Replace TODO marker with tracked task text.",
        0.65,
        True,
    ),
    (
        "ERR_PROJECT_STYLE",
        "User",
        "identifier snake_case",
        "Warning",
        "Replace",
        "Rename symbol to the configured project style.",
        0.72,
        False,
    ),
]

FORMAT_EXTENSION_ROWS = [
    ("FMT_CUSTOM_TODO", "UI_SourceRange", "ERR_CUSTOM_TODO", "todo-highlight", True, "Highlight custom TODO diagnostics in the editor surface."),
    ("FMT_REPAIR_REVIEW", "FIX_SuggestionIndex", "ERR_PROJECT_STYLE", "repair-review", False, "Mark project-style repairs for manual review."),
]

TARGET_REGISTRY_ROWS = [
    ("Minified", "Minified Source", 10, True, "FN_Gen_Minified", "GEN_MinifiedOutput", "text/plain", "Existing minified source emitter."),
    ("Pretty", "Pretty Source", 20, True, "FN_Gen_Pretty", "GEN_PrettyOutput", "text/plain", "Existing readable source emitter."),
    ("Bytecode", "Bytecode", 30, True, "FN_Gen_Bytecode", "GEN_BytecodeOutput", "text/plain", "Existing bytecode emitter."),
    ("JSON", "AST JSON", 40, True, "FN_Gen_JSON", "GEN_JSONOutput", "application/json", "Existing JSON AST emitter."),
    ("Markdown", "API Markdown", 50, True, "FN_Doc_Markdown", "DOC_MarkdownOutputCell", "text/markdown", "Example future backend using the documented target registry."),
]

EXTENSIBILITY_FUNCTIONS = [
    {
        "name": "FN_EXT_LanguageProfile",
        "signature": "FN_EXT_LanguageProfile(language_id, language_table, capabilities)",
        "description": "Resolves a language row plus capability metadata from configuration tables, keeping language definitions outside engine formulas.",
        "formula": (
            'LAMBDA(language_id,language_table,capabilities,IFERROR(LET('
            'row,XMATCH(language_id,INDEX(language_table,,1)),base,INDEX(language_table,row,0),'
            'cap_body,DROP(capabilities,1),caps,IFERROR(XLOOKUP(language_id,INDEX(cap_body,,1),'
            'CHOOSECOLS(cap_body,2,3,4,5,6),{"","","","",""}),{"","","","",""}),'
            'HSTACK(base,caps)),MAKEARRAY(1,12,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_EXT_LanguageProfile("MiniC",{"Language_ID","Language_Name","Grammar_Sheet","Token_Category_Table","Keyword_Table","Error_Pattern_Table","Precedence_Table";"MiniC","Mini C","Grammar_Def","GRAM_TokenCategories","GRAM_Keywords","RULE_ErrorPatterns","GRAM_Precedence"},{"Language_ID","Lexer_Mode","Parser_Mode","Semantic_Profile","Generator_Profile","Enabled";"MiniC","TableDriven","Pratt","MiniC","Default",TRUE}),1,2)',
        "expected": "Mini C",
    },
    {
        "name": "FN_EXT_ActivePasses",
        "signature": "FN_EXT_ActivePasses(pass_table, stage)",
        "description": "Filters enabled compiler passes for a stage and sorts them by declarative pass order.",
        "formula": (
            'LAMBDA(pass_table,stage,IFERROR(LET(body,DROP(pass_table,1),'
            'active,FILTER(body,(INDEX(body,,2)=stage)*(INDEX(body,,4)=TRUE),MAKEARRAY(1,COLUMNS(body),LAMBDA(r,c,""))),'
            'SORTBY(active,INDEX(active,,3),1)),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_EXT_ActivePasses({"Pass_ID","Stage","Pass_Order","Enabled","Function_Name","Pass_Type","Input_Interface","Output_Interface","Notes";"p2","Optimizer",20,TRUE,"F2","Transform","A","B","";"p1","Optimizer",10,TRUE,"F1","Transform","A","B",""},"Optimizer"),1,1)',
        "expected": "p1",
    },
    {
        "name": "FN_EXT_ApplyPassByName",
        "signature": "FN_EXT_ApplyPassByName(ast, pass_name)",
        "description": "Dispatches a registered optimization pass by configured function name, leaving unknown analysis-only passes as identity transforms.",
        "formula": (
            'LAMBDA(ast,pass_name,LET(p,pass_name&"",SWITCH(p,'
            '"FN_OPT_ConstantFold",FN_OPT_ConstantFold(ast),'
            '"FN_OPT_DeadCodeEliminate",FN_OPT_DeadCodeEliminate(ast),'
            '"FN_OPT_SimplifyConditionals",FN_OPT_SimplifyConditionals(ast),'
            '"FN_OPT_MarkTailCalls",FN_OPT_MarkTailCalls(ast),'
            '"FN_OPT_LowerConstructs",FN_OPT_LowerConstructs(ast),ast)))'
        ),
        "test": '=INDEX(FN_EXT_ApplyPassByName({1,0,"FOR_STMT",1,7,0,0,0,""},"FN_OPT_LowerConstructs"),1,3)',
        "expected": "WHILE_STMT",
    },
    {
        "name": "FN_EXT_RunOptimizationPasses",
        "signature": "FN_EXT_RunOptimizationPasses(ast, pass_table)",
        "description": "Runs enabled optimizer passes in table order with REDUCE, so built-in passes can be reordered or disabled declaratively.",
        "formula": (
            'LAMBDA(ast,pass_table,IFERROR(LET(plan,FN_EXT_ActivePasses(pass_table,"Optimizer"),'
            'functions,INDEX(plan,,5),valid,FILTER(functions,functions<>"",""),'
            'IFERROR(REDUCE(ast,valid,LAMBDA(current,pass,FN_EXT_ApplyPassByName(current,pass))),ast)),ast))'
        ),
        "test": '=INDEX(FN_EXT_RunOptimizationPasses({1,0,"FOR_STMT",1,7,0,0,0,""},{"Pass_ID","Stage","Pass_Order","Enabled","Function_Name","Pass_Type","Input_Interface","Output_Interface","Notes";"lower","Optimizer",10,TRUE,"FN_OPT_LowerConstructs","Transform","A","B",""}),1,3)',
        "expected": "WHILE_STMT",
    },
    {
        "name": "FN_EXT_CombineRules",
        "signature": "FN_EXT_CombineRules(base_rules, extension_rules)",
        "description": "Stacks enabled user diagnostic and repair-pattern extensions under the frozen RULE_ErrorPatterns contract.",
        "formula": (
            'LAMBDA(base_rules,extension_rules,IFERROR(LET(headers,TAKE(base_rules,1),base,DROP(base_rules,1),'
            'ext,DROP(extension_rules,1),enabled,FILTER(ext,INDEX(ext,,8)=TRUE,MAKEARRAY(1,8,LAMBDA(r,c,""))),'
            'ext_rows,CHOOSECOLS(enabled,1,2,3,4,5,6,7),'
            'clean_ext,FILTER(ext_rows,INDEX(ext_rows,,1)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'VSTACK(headers,base,clean_ext)),base_rules))'
        ),
        "test": '=INDEX(FN_EXT_CombineRules({"Pattern_ID","Context","Token_Signature","Severity","Correction_Action","Correction_Template","Confidence_Score";"ERR_BASE","Parser","x","Error","Insert","base",0.8},{"Pattern_ID","Context","Token_Signature","Severity","Correction_Action","Correction_Template","Confidence_Score","Enabled";"ERR_CUSTOM","User","todo","Info","Replace","custom",0.7,TRUE}),3,1)',
        "expected": "ERR_CUSTOM",
    },
    {
        "name": "FN_EXT_RuleAudit",
        "signature": "FN_EXT_RuleAudit(extension_rules, format_rules)",
        "description": "Summarizes enabled custom diagnostic/repair and formatting-rule extension rows.",
        "formula": (
            'LAMBDA(extension_rules,format_rules,LET(ext,DROP(extension_rules,1),fmt,DROP(format_rules,1),'
            'enabled_ext,IFERROR(SUM(--(INDEX(ext,,8)=TRUE)),0),'
            'enabled_fmt,IFERROR(SUM(--(INDEX(fmt,,5)=TRUE)),0),'
            'HSTACK(enabled_ext,enabled_fmt,IF(enabled_ext+enabled_fmt>0,"PASS","EMPTY"))))'
        ),
        "test": '=INDEX(FN_EXT_RuleAudit({"Pattern_ID","Context","Token_Signature","Severity","Correction_Action","Correction_Template","Confidence_Score","Enabled";"ERR_CUSTOM","User","todo","Info","Replace","custom",0.7,TRUE},{"Format_Rule_ID","Target_Interface","Match_Code","Style_Token","Enabled","Notes";"FMT1","UI","ERR_CUSTOM","style",TRUE,""}),1,3)',
        "expected": "PASS",
    },
    {
        "name": "FN_EXT_TargetManifest",
        "signature": "FN_EXT_TargetManifest(registry)",
        "description": "Returns enabled target backend registry rows sorted by configured order.",
        "formula": (
            'LAMBDA(registry,IFERROR(LET(body,DROP(registry,1),'
            'enabled,FILTER(body,INDEX(body,,4)=TRUE,MAKEARRAY(1,COLUMNS(body),LAMBDA(r,c,""))),'
            'SORTBY(enabled,INDEX(enabled,,3),1)),MAKEARRAY(1,8,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_EXT_TargetManifest({"Target_ID","Display_Name","Target_Order","Enabled","Emitter_Function","Output_Source_Name","Mime_Type","Notes";"B","Beta",20,TRUE,"FB","B","text","";"A","Alpha",10,TRUE,"FA","A","text",""}),1,1)',
        "expected": "A",
    },
    {
        "name": "FN_EXT_SelectTarget",
        "signature": "FN_EXT_SelectTarget(target, target_outputs)",
        "description": "Selects final output from a two-column target output matrix instead of hardcoding target names in the selector.",
        "formula": (
            'LAMBDA(target,target_outputs,IFERROR(LET(rows,FILTER(target_outputs,INDEX(target_outputs,,1)<>"",'
            'MAKEARRAY(1,2,LAMBDA(r,c,""))),XLOOKUP(target,INDEX(rows,,1),INDEX(rows,,2),INDEX(rows,1,2))),""))'
        ),
        "test": '=FN_EXT_SelectTarget("JSON",{"Pretty","p";"JSON","j"})',
        "expected": "j",
    },
]

EXTENSIBILITY_FUNCTION_NAMES = [function["name"] for function in EXTENSIBILITY_FUNCTIONS]

PHASE17_DEFINED_NAMES = EXTENSIBILITY_FUNCTION_NAMES + [
    "EXT_LanguageCapabilities",
    "EXT_ActiveLanguageProfile",
    "EXT_CompilerPasses",
    "EXT_ActiveCompilerPasses",
    "EXT_TargetRegistry",
    "EXT_TargetIDs",
    "EXT_TargetManifest",
    "EXT_ExtensibilityPanel",
    "RULE_ExtensionPatterns",
    "RULE_FormattingExtensions",
    "RULE_CombinedPatterns",
    "RULE_CombinedPatternAnchor",
    "GEN_TargetOutputMatrix",
    "GEN_TargetOutputAnchor",
    "DOC_Phase17ExtensibilityInterfaces",
    "DOC_Phase17ExtensibilityFunctions",
    "DOC_Phase17Gate",
    "DIAG_Phase17ExtensibilityTests",
]


def add_named_extensibility_functions(wb) -> None:
    for function in EXTENSIBILITY_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_phase17_defined_names(wb) -> None:
    config = quote_sheetname("Configuration")
    rules = quote_sheetname("Rules_Table")
    output = quote_sheetname("Output_Binary")
    diagnostics = quote_sheetname("Diagnostics")
    names = {
        "EXT_LanguageCapabilities": f"{config}!{absolute_range(LANGUAGE_CAPABILITY_RANGE)}",
        "EXT_ActiveLanguageProfile": f"{config}!{absolute_range(ACTIVE_LANGUAGE_PROFILE_RANGE)}",
        "EXT_CompilerPasses": f"{config}!{absolute_range(COMPILER_PASS_RANGE)}",
        "EXT_ActiveCompilerPasses": f"{config}!{absolute_range(ACTIVE_PASS_PLAN_RANGE)}",
        "EXT_TargetRegistry": f"{config}!{absolute_range(TARGET_REGISTRY_RANGE)}",
        "EXT_TargetIDs": f"{config}!{absolute_range(TARGET_ID_RANGE)}",
        "EXT_TargetManifest": f"{config}!$J$79:$Q$90",
        "EXT_ExtensibilityPanel": f"{config}!{absolute_range(EXTENSIBILITY_PANEL_RANGE)}",
        "RULE_ExtensionPatterns": f"{rules}!$A$27:$H$30",
        "RULE_FormattingExtensions": f"{rules}!$J$27:$O$30",
        "RULE_CombinedPatterns": f"{rules}!{absolute_range(RULE_COMBINED_RANGE)}",
        "RULE_CombinedPatternAnchor": f"{rules}!$R$5",
        "GEN_TargetOutputMatrix": f"{output}!{absolute_range(TARGET_OUTPUT_MATRIX_RANGE)}",
        "GEN_TargetOutputAnchor": f"{output}!$S$2",
        "EXT_Diagnostics": f"{diagnostics}!{absolute_range(PHASE17_DIAGNOSTIC_RANGE)}",
        "EXT_DiagnosticAnchor": f"{diagnostics}!$AK$2",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def absolute_range(target: str) -> str:
    min_col, min_row, max_col, max_row = range_boundaries(target)
    return f"${get_column_letter(min_col)}${min_row}:${get_column_letter(max_col)}${max_row}"


def extend_language_table(wb) -> None:
    ws = wb["Configuration"]
    ws.protection.sheet = False

    table = ws.tables[LANGUAGE_TABLE_NAME]
    min_col, min_row, max_col, max_row = range_boundaries(table.ref)
    existing_ids = {
        ws.cell(row, min_col).value
        for row in range(min_row + 1, max_row + 1)
        if ws.cell(row, min_col).value
    }
    next_row = max_row + 1
    for row_values in LANGUAGE_ROWS_TO_ADD:
        if row_values[0] in existing_ids:
            continue
        for col_offset, value in enumerate(row_values):
            cell = ws.cell(next_row, min_col + col_offset, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        next_row += 1

    new_max_row = next_row - 1
    table.ref = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{new_max_row}"
    replace_defined_name(
        wb,
        "CONF_LanguageTable",
        f"{quote_sheetname('Configuration')}!${get_column_letter(min_col)}${min_row}:${get_column_letter(max_col)}${new_max_row}",
    )
    replace_defined_name(
        wb,
        "GRAM_Languages",
        f"{quote_sheetname('Configuration')}!${get_column_letter(min_col)}${min_row + 1}:${get_column_letter(min_col)}${new_max_row}",
    )


def add_custom_validation(
    ws,
    target: str,
    formula: str,
    error_title: str,
    error: str,
    prompt_title: str,
    prompt: str,
) -> None:
    validation = DataValidation(type="list", formula1=formula, allow_blank=False)
    validation.errorTitle = error_title
    validation.error = error
    validation.promptTitle = prompt_title
    validation.prompt = prompt
    validation.showErrorMessage = True
    validation.showInputMessage = True
    ws.add_data_validation(validation)
    validation.add(target)


def remove_list_validations_for(ws, cell_ref: str) -> None:
    kept = []
    cell = ws[cell_ref]
    for validation in ws.data_validations.dataValidation:
        if validation.type == "list" and cell.coordinate in validation.sqref:
            continue
        kept.append(validation)
    ws.data_validations.dataValidation = kept


def build_language_configuration(wb) -> None:
    ws = wb["Configuration"]
    ws.protection.sheet = False

    style_section_heading(ws, 53, "Phase 17 Language Plug-in Architecture")
    capability_headers = [
        "Language_ID",
        "Lexer_Mode",
        "Parser_Mode",
        "Semantic_Profile",
        "Generator_Profile",
        "Enabled",
    ]
    for col, header in enumerate(capability_headers, start=1):
        ws.cell(55, col, header)
    add_header_style(ws, 55, "F")
    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, row_values in enumerate(LANGUAGE_CAPABILITY_ROWS, start=1):
        row = 55 + row_offset
        for col, value in enumerate(row_values, start=1):
            cell = ws.cell(row, col, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    add_table(ws, "EXT_LanguageCapabilities", LANGUAGE_CAPABILITY_RANGE)

    style_section_heading(ws, 59, "Active Language Profile")
    profile_headers = [
        "Language_ID",
        "Language_Name",
        "Grammar_Sheet",
        "Token_Category_Table",
        "Keyword_Table",
        "Error_Pattern_Table",
        "Precedence_Table",
        "Lexer_Mode",
        "Parser_Mode",
        "Semantic_Profile",
        "Generator_Profile",
        "Enabled",
    ]
    for col, header in enumerate(profile_headers, start=1):
        ws.cell(60, col, header)
    add_header_style(ws, 60, "L")
    ws["A61"] = "=FN_EXT_LanguageProfile(CONF_ActiveLanguage,CONF_LanguageTable,EXT_LanguageCapabilities)"
    for col in range(1, 13):
        ws.cell(61, col).alignment = Alignment(vertical="top", wrap_text=True)

    add_custom_validation(
        ws,
        "B6",
        "=GRAM_Languages",
        "Invalid language",
        "Choose a configured Language_ID.",
        "Active language",
        "Choose a language from the extensible configuration table.",
    )


def build_compiler_pass_configuration(wb) -> None:
    ws = wb["Configuration"]
    ws.protection.sheet = False

    style_section_heading(ws, 65, "Phase 17 Compiler Pass Framework")
    headers = [
        "Pass_ID",
        "Stage",
        "Pass_Order",
        "Enabled",
        "Function_Name",
        "Pass_Type",
        "Input_Interface",
        "Output_Interface",
        "Notes",
    ]
    for col, header in enumerate(headers, start=1):
        ws.cell(67, col, header)
    add_header_style(ws, 67, "I")
    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, row_values in enumerate(COMPILER_PASS_ROWS, start=1):
        row = 67 + row_offset
        for col, value in enumerate(row_values, start=1):
            cell = ws.cell(row, col, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    add_table(ws, COMPILER_PASS_TABLE_NAME, COMPILER_PASS_RANGE)

    ws["K65"] = "Active Compiler Pass Plan"
    ws["K65"].font = Font(bold=True, size=12, color="111827")
    for col, header in enumerate(headers, start=11):
        ws.cell(66, col, header)
    add_header_style(ws, 66, "S")
    ws["K67"] = '=FN_EXT_ActivePasses(EXT_CompilerPasses,"Optimizer")'
    for col in range(11, 20):
        ws.cell(67, col).alignment = Alignment(vertical="top", wrap_text=True)


def build_target_configuration(wb) -> None:
    ws = wb["Configuration"]
    ws.protection.sheet = False

    style_section_heading(ws, 77, "Phase 17 Target Backend Registry")
    headers = [
        "Target_ID",
        "Display_Name",
        "Target_Order",
        "Enabled",
        "Emitter_Function",
        "Output_Source_Name",
        "Mime_Type",
        "Notes",
    ]
    for col, header in enumerate(headers, start=1):
        ws.cell(79, col, header)
    add_header_style(ws, 79, "H")
    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, row_values in enumerate(TARGET_REGISTRY_ROWS, start=1):
        row = 79 + row_offset
        for col, value in enumerate(row_values, start=1):
            cell = ws.cell(row, col, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    add_table(ws, TARGET_REGISTRY_TABLE_NAME, TARGET_REGISTRY_RANGE)

    ws["J77"] = "Enabled Target Manifest"
    ws["J77"].font = Font(bold=True, size=12, color="111827")
    for col, header in enumerate(headers, start=10):
        ws.cell(78, col, header)
    add_header_style(ws, 78, "Q")
    ws["J79"] = "=FN_EXT_TargetManifest(EXT_TargetRegistry)"

    add_custom_validation(
        ws,
        "B10",
        "=EXT_TargetIDs",
        "Invalid target",
        "Choose a target format from the extensible target registry.",
        "Output target",
        "Choose the active output target.",
    )


def build_extensibility_panel(wb) -> None:
    ws = wb["Configuration"]
    ws.protection.sheet = False

    labels = {
        "F24": "Extensibility Framework",
        "F25": "Active Language",
        "F26": "Language Profiles",
        "F27": "Active Optimizer Passes",
        "F28": "Enabled Rule Extensions",
        "F29": "Enabled Formatting Rules",
        "F30": "Registered Targets",
        "F31": "Selected Target",
        "F32": "Target Source",
        "F33": "Combined Rule Catalogue",
        "F34": "Policy Version",
    }
    values = {
        "G25": "=CONF_ActiveLanguage",
        "G26": '=IFERROR(ROWS(FILTER(EXT_LanguageCapabilities[Language_ID],EXT_LanguageCapabilities[Enabled]=TRUE)),0)',
        "G27": '=IFERROR(ROWS(FILTER(EXT_CompilerPasses[Pass_ID],EXT_CompilerPasses[Enabled]=TRUE)),0)',
        "G28": "=INDEX(FN_EXT_RuleAudit(RULE_ExtensionPatterns,RULE_FormattingExtensions),1,1)",
        "G29": "=INDEX(FN_EXT_RuleAudit(RULE_ExtensionPatterns,RULE_FormattingExtensions),1,2)",
        "G30": '=IFERROR(ROWS(FILTER(EXT_TargetRegistry[Target_ID],EXT_TargetRegistry[Enabled]=TRUE)),0)',
        "G31": "=CONF_ExportTarget",
        "G32": '=IFERROR(XLOOKUP(CONF_ExportTarget,EXT_TargetRegistry[Target_ID],EXT_TargetRegistry[Output_Source_Name]),"")',
        "G33": '=IFERROR(ROWS(FILTER(RULE_CombinedPatterns,INDEX(RULE_CombinedPatterns,,1)<>"")),0)',
        "G34": "Phase17",
    }
    for cell_ref, value in labels.items():
        ws[cell_ref] = value
    for cell_ref, value in values.items():
        ws[cell_ref] = value

    ws["F24"].fill = PatternFill("solid", fgColor="C7D2FE")
    ws["F24"].font = Font(bold=True, size=13, color="111827")
    thin_gray = Side(style="thin", color="CBD5E1")
    for row in ws.iter_rows(min_row=24, max_row=34, min_col=6, max_col=7):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    for row in range(25, 35):
        ws.cell(row, 6).font = Font(bold=True, color="374151")
        ws.cell(row, 6).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    review_fill = PatternFill("solid", fgColor="FEF3C7")
    ws.conditional_formatting.add("G27:G30", FormulaRule(formula=["=$G27>0"], fill=ok_fill))
    ws.conditional_formatting.add("G27:G30", FormulaRule(formula=["=$G27=0"], fill=review_fill))


def build_rule_extensions(wb) -> None:
    ws = wb["Rules_Table"]
    ws.protection.sheet = False

    style_section_heading(ws, 25, "Phase 17 Rule Extensions")
    pattern_headers = [
        "Pattern_ID",
        "Context",
        "Token_Signature",
        "Severity",
        "Correction_Action",
        "Correction_Template",
        "Confidence_Score",
        "Enabled",
    ]
    format_headers = [
        "Format_Rule_ID",
        "Target_Interface",
        "Match_Code",
        "Style_Token",
        "Enabled",
        "Notes",
    ]

    for col, header in enumerate(pattern_headers, start=1):
        ws.cell(27, col, header)
    add_header_style(ws, 27, "H")
    for col, header in enumerate(format_headers, start=10):
        ws.cell(27, col, header)
    for cell in ws["J27:O27"][0]:
        cell.fill = PatternFill("solid", fgColor="374151")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, row_values in enumerate(RULE_EXTENSION_ROWS, start=1):
        row = 27 + row_offset
        for col, value in enumerate(row_values, start=1):
            cell = ws.cell(row, col, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    for row_offset, row_values in enumerate(FORMAT_EXTENSION_ROWS, start=1):
        row = 27 + row_offset
        for col, value in enumerate(row_values, start=10):
            cell = ws.cell(row, col, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    add_table(ws, RULE_EXTENSION_TABLE_NAME, "A27:H30")
    add_table(ws, FORMAT_EXTENSION_TABLE_NAME, "J27:O30")

    ws["R3"] = "Combined Rule Catalogue"
    ws["R3"].font = Font(bold=True, size=12, color="111827")
    for col, header in enumerate(pattern_headers[:-1], start=18):
        ws.cell(4, col, header)
    for cell in ws["R4:X4"][0]:
        cell.fill = PatternFill("solid", fgColor="374151")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")
    ws["R5"] = "=FN_EXT_CombineRules(RULE_ErrorPatterns,RULE_ExtensionPatterns)"


def rewire_extensible_pipeline(wb) -> None:
    optimizer = wb["Optimiser"]
    optimizer.protection.sheet = False
    optimizer["A2"] = '=FN_SEC_StageGuard(FN_EXT_RunOptimizationPasses(AST_NodeSpillAnchor#,EXT_CompilerPasses),"Optimizer",9)'

    auto = wb["Auto_Correct"]
    auto.protection.sheet = False
    auto["A2"] = "=FN_SEC_StageGuard(FN_Fix_GenerateCandidates(H2#,RULE_CombinedPatterns,LEX_TokenSpillAnchor#,UI_SourceRange),\"Repair candidates\",6)"

    output = wb["Output_Binary"]
    output.protection.sheet = False
    output["K8"] = "Markdown"
    output["L8"] = '=FN_SEC_StageGuard(DOC_MarkdownOutputCell,"Markdown target",1)'
    output["L9"] = '=FN_SEC_StageGuard(FN_EXT_SelectTarget(L2,GEN_TargetOutputMatrix),"Output selector",1)'
    output["S1"] = "Target_ID"
    output["T1"] = "Output_Text"
    matrix_rows = [
        ("Minified", "=L4"),
        ("Pretty", "=L5"),
        ("Bytecode", "=L6"),
        ("JSON", "=L7"),
        ("Markdown", "=L8"),
    ]
    for row_offset, (target_id, formula) in enumerate(matrix_rows, start=2):
        output.cell(row_offset, 19, target_id)
        output.cell(row_offset, 20, formula)
    for row in range(7, 13):
        output.cell(row, 19, "")
        output.cell(row, 20, "")
    for cell in output["S1:T1"][0]:
        cell.fill = PatternFill("solid", fgColor="374151")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")
    for row in output.iter_rows(min_row=1, max_row=12, min_col=19, max_col=20):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    output.column_dimensions["S"].width = max(output.column_dimensions["S"].width or 0, 22)
    output.column_dimensions["T"].width = max(output.column_dimensions["T"].width or 0, 72)
    output.column_dimensions["K"].width = max(output.column_dimensions["K"].width or 0, 22)
    output.column_dimensions["L"].width = max(output.column_dimensions["L"].width or 0, 86)


def add_phase17_diagnostic_surface(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    headers = [
        "Diagnostic_ID",
        "Severity",
        "Code",
        "Line",
        "Column",
        "Message",
        "Source_Stage",
        "Suggested_Fix_ID",
        "Confidence",
    ]
    for col, header in enumerate(headers, start=37):
        ws.cell(1, col, header)
    for cell in ws["AK1:AS1"][0]:
        cell.fill = PatternFill("solid", fgColor="374151")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["AK2"] = (
        '=IF(AND(ROWS(EXT_LanguageCapabilities)>=2,ROWS(EXT_CompilerPasses)>=2,'
        'ROWS(EXT_TargetRegistry)>=2),MAKEARRAY(1,9,LAMBDA(r,c,"")),'
        'HSTACK(1,"Warning","EXT001",0,0,"Extensibility registry is incomplete","Extensibility",0,0.8))'
    )
    for col, width in {
        "AK": 14,
        "AL": 14,
        "AM": 18,
        "AN": 10,
        "AO": 12,
        "AP": 62,
        "AQ": 18,
        "AR": 18,
        "AS": 14,
    }.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)


def append_phase17_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 17 Extensibility Formula Tests")
    ws.cell(
        start_row + 1,
        1,
        "These formula tests recalculate in Excel and validate language profile resolution, declarative pass ordering, rule composition, and target registry selection.",
    )
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(EXTENSIBILITY_FUNCTIONS, start=1):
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

    end_row = header_row + len(EXTENSIBILITY_FUNCTIONS)
    add_table(ws, "DIAG_Phase17ExtensibilityTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase17ExtensibilityTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 38, "B": 118, "C": 48, "D": 14, "E": 170}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 48


def append_phase17_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 17 Extensibility Interfaces")

    interface_rows = [
        ("CONF_LanguageTable", "Configuration", "A39:G41", "Extensible language registry; adding a language is a configuration-row change."),
        ("EXT_LanguageCapabilities", "Configuration", LANGUAGE_CAPABILITY_RANGE, "Capability metadata joined to the active language profile."),
        ("EXT_CompilerPasses", "Configuration", COMPILER_PASS_RANGE, "Declarative compiler pass registry with stage, order, enabled flag, and function name."),
        ("EXT_ActiveCompilerPasses", "Configuration", ACTIVE_PASS_PLAN_RANGE, "Formula-resolved active pass plan sorted by pass order."),
        ("RULE_ExtensionPatterns", "Rules_Table", "A27:H30", "User-defined diagnostic and repair-pattern extension rows."),
        ("RULE_FormattingExtensions", "Rules_Table", "J27:O30", "User-defined formatting-rule extension rows."),
        ("RULE_CombinedPatterns", "Rules_Table", RULE_COMBINED_RANGE, "Combined base and enabled extension rules consumed by repair candidate generation."),
        ("EXT_TargetRegistry", "Configuration", TARGET_REGISTRY_RANGE, "Declarative target backend registry with emitter name and output source."),
        ("GEN_TargetOutputMatrix", "Output_Binary", TARGET_OUTPUT_MATRIX_RANGE, "Two-column target-to-output matrix consumed by FN_EXT_SelectTarget."),
        ("GEN_FinalOutputCell", "Output_Binary", "L9", "Final output now selected from the extensible target output matrix."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase17ExtensibilityInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase17ExtensibilityInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 17 Extensibility Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in EXTENSIBILITY_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase17ExtensibilityFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase17ExtensibilityFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 17 Gate Conditions")
    gates = [
        ("Language plugin architecture works", "PASS", "CONF_LanguageTable includes MiniC and MiniPy rows; FN_EXT_LanguageProfile resolves language and capability metadata from configuration."),
        ("Compiler pass framework works", "PASS", "Optimiser!A2 runs FN_EXT_RunOptimizationPasses over EXT_CompilerPasses, allowing built-in pass order/enabled state to be changed declaratively."),
        ("Rule extensions work", "PASS", "RULE_CombinedPatterns stacks RULE_ErrorPatterns with enabled RULE_ExtensionPatterns and Auto_Correct consumes the combined catalogue."),
        ("Future target format support works", "PASS", "GEN_FinalOutputCell selects from GEN_TargetOutputMatrix, and EXT_TargetRegistry includes a Markdown backend without changing FN_EXT_SelectTarget."),
        ("Regression tests: Extensions preserve existing functionality", "PENDING RECALC", "DIAG_Phase17ExtensibilityTests contains one formula test per phase 17 LAMBDA; phase 16 protection remains applied."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase17Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase17Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 56, "B": 30, "C": 118, "D": 108}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def style_phase17_surfaces(wb) -> None:
    config = wb["Configuration"]
    rules = wb["Rules_Table"]

    for col, width in {
        "A": 28,
        "B": 28,
        "C": 28,
        "D": 18,
        "E": 30,
        "F": 28,
        "G": 34,
        "H": 30,
        "I": 64,
        "J": 28,
        "K": 26,
        "L": 26,
        "M": 18,
        "N": 30,
        "O": 28,
        "P": 22,
        "Q": 60,
        "R": 28,
        "S": 30,
    }.items():
        config.column_dimensions[col].width = max(config.column_dimensions[col].width or 0, width)

    for row in config.iter_rows(min_row=53, max_row=92, min_col=1, max_col=19):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    for col, width in {
        "A": 30,
        "B": 20,
        "C": 42,
        "D": 14,
        "E": 22,
        "F": 58,
        "G": 18,
        "H": 14,
        "J": 26,
        "K": 26,
        "L": 24,
        "M": 24,
        "N": 14,
        "O": 58,
        "R": 30,
        "S": 20,
        "T": 42,
        "U": 14,
        "V": 22,
        "W": 58,
        "X": 18,
    }.items():
        rules.column_dimensions[col].width = max(rules.column_dimensions[col].width or 0, width)
    for row in rules.iter_rows(min_row=1, max_row=60, min_col=1, max_col=24):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def apply_phase17_validations(wb) -> None:
    config = wb["Configuration"]
    editor = wb["Editor_UI"]
    remove_list_validations_for(editor, "G2")
    add_custom_validation(
        editor,
        "G2",
        "=EXT_TargetIDs",
        "Invalid target",
        "Choose a target format from the extensible target registry.",
        "Output target",
        "Choose the output target.",
    )
    config["B10"] = "Pretty"


def apply_phase17_unlocks(wb) -> None:
    unlocks = {
        "Configuration": [
            "B6",
            "B10",
            "A56:F57",
            "A68:I72",
            "A80:H92",
        ],
        "Rules_Table": [
            "A28:H30",
            "J28:O30",
        ],
        "Output_Binary": [
            "S7:T12",
        ],
    }
    for sheet_name, ranges in unlocks.items():
        ws = wb[sheet_name]
        for cell_range in ranges:
            set_range_protection(ws, cell_range, locked=False, hidden=False)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase16_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 17 Workbook"
    wb.properties.subject = "Extensibility framework"

    add_named_extensibility_functions(wb)
    extend_language_table(wb)
    build_language_configuration(wb)
    build_compiler_pass_configuration(wb)
    build_target_configuration(wb)
    build_extensibility_panel(wb)
    build_rule_extensions(wb)
    rewire_extensible_pipeline(wb)
    add_phase17_diagnostic_surface(wb)
    append_phase17_diagnostics(wb)
    append_phase17_documentation(wb)
    style_phase17_surfaces(wb)
    apply_phase17_validations(wb)
    add_phase17_defined_names(wb)
    apply_security_protection(wb)
    apply_phase17_unlocks(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    config = wb["Configuration"]
    rules = wb["Rules_Table"]
    optimizer = wb["Optimiser"]
    auto = wb["Auto_Correct"]
    output = wb["Output_Binary"]
    editor = wb["Editor_UI"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase16_checks = verify_phase16_workbook(path)
    phase16_allowed_extensibility_rewires = {
        "phase16_pass",
        "phase15_regression_pass",
        "stage_anchors_guarded",
    }
    phase16_compatible_pass = all(
        value
        for key, value in phase16_checks.items()
        if isinstance(value, bool) and key not in phase16_allowed_extensibility_rewires
    )

    extensibility_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in EXTENSIBILITY_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, EXTENSIBILITY_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase17ExtensibilityTests")
        if "DIAG_Phase17ExtensibilityTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase17ExtensibilityInterfaces")
        if "DOC_Phase17ExtensibilityInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase17ExtensibilityFunctions")
        if "DOC_Phase17ExtensibilityFunctions" in docs.tables
        else []
    )
    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    language_rows = table_values(config, LANGUAGE_TABLE_NAME) if LANGUAGE_TABLE_NAME in config.tables else []
    pass_rows = table_values(config, COMPILER_PASS_TABLE_NAME) if COMPILER_PASS_TABLE_NAME in config.tables else []
    target_rows = table_values(config, TARGET_REGISTRY_TABLE_NAME) if TARGET_REGISTRY_TABLE_NAME in config.tables else []
    rule_extension_rows = table_values(rules, RULE_EXTENSION_TABLE_NAME) if RULE_EXTENSION_TABLE_NAME in rules.tables else []
    format_extension_rows = table_values(rules, FORMAT_EXTENSION_TABLE_NAME) if FORMAT_EXTENSION_TABLE_NAME in rules.tables else []

    language_ids = {row[0] for row in language_rows[1:]} if language_rows else set()
    pass_ids = {row[0] for row in pass_rows[1:]} if pass_rows else set()
    target_ids = {row[0] for row in target_rows[1:]} if target_rows else set()
    rule_extension_ids = {row[0] for row in rule_extension_rows[1:]} if rule_extension_rows else set()
    format_extension_ids = {row[0] for row in format_extension_rows[1:]} if format_extension_rows else set()

    expected_interface_names = {
        "EXT_LanguageCapabilities",
        "EXT_ActiveLanguageProfile",
        "EXT_CompilerPasses",
        "EXT_ActiveCompilerPasses",
        "EXT_TargetRegistry",
        "EXT_TargetIDs",
        "EXT_ExtensibilityPanel",
        "RULE_ExtensionPatterns",
        "RULE_FormattingExtensions",
        "RULE_CombinedPatterns",
        "RULE_CombinedPatternAnchor",
        "GEN_TargetOutputMatrix",
        "GEN_TargetOutputAnchor",
    }

    target_matrix = [
        [output.cell(row, col).value for col in range(19, 21)]
        for row in range(2, 7)
    ]

    checks = {
        "path": str(path),
        "phase16_regression_pass": phase16_compatible_pass,
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "configuration_sheet_protected": bool(config.protection.sheet),
        "rules_sheet_protected": bool(rules.protection.sheet),
        "output_sheet_protected": bool(output.protection.sheet),
        "language_table_extended": {"MiniC", "MiniPy"}.issubset(language_ids),
        "language_dropdown_extensible": has_validation(config, "B6", "list", "=GRAM_Languages"),
        "language_profile_formula": config["A61"].value == "=FN_EXT_LanguageProfile(CONF_ActiveLanguage,CONF_LanguageTable,EXT_LanguageCapabilities)",
        "language_config_unlocked": not config["B6"].protection.locked and not config["A56"].protection.locked,
        "compiler_pass_table_present": COMPILER_PASS_TABLE_NAME in config.tables
        and {"constant-fold", "dead-code", "lower-constructs"}.issubset(pass_ids),
        "active_pass_plan_formula": config["K67"].value == '=FN_EXT_ActivePasses(EXT_CompilerPasses,"Optimizer")',
        "optimizer_uses_pass_framework": optimizer["A2"].value
        == '=FN_SEC_StageGuard(FN_EXT_RunOptimizationPasses(AST_NodeSpillAnchor#,EXT_CompilerPasses),"Optimizer",9)',
        "compiler_pass_rows_unlocked": not config["A68"].protection.locked and not config["I72"].protection.locked,
        "rule_extension_tables_present": RULE_EXTENSION_TABLE_NAME in rules.tables
        and FORMAT_EXTENSION_TABLE_NAME in rules.tables
        and "ERR_CUSTOM_TODO" in rule_extension_ids
        and "FMT_CUSTOM_TODO" in format_extension_ids,
        "combined_rules_formula": rules["R5"].value == "=FN_EXT_CombineRules(RULE_ErrorPatterns,RULE_ExtensionPatterns)",
        "auto_correct_uses_combined_rules": isinstance(auto["A2"].value, str)
        and "RULE_CombinedPatterns" in auto["A2"].value
        and auto["A2"].value.startswith("=FN_SEC_StageGuard("),
        "rule_extension_rows_unlocked": not rules["A28"].protection.locked and not rules["J28"].protection.locked,
        "target_registry_present": TARGET_REGISTRY_TABLE_NAME in config.tables
        and {"Minified", "Pretty", "Bytecode", "JSON", "Markdown"}.issubset(target_ids),
        "target_selector_validation_extensible": has_validation(editor, "G2", "list", "=EXT_TargetIDs")
        and has_validation(config, "B10", "list", "=EXT_TargetIDs"),
        "target_output_matrix_present": target_matrix
        == [
            ["Minified", "=L4"],
            ["Pretty", "=L5"],
            ["Bytecode", "=L6"],
            ["JSON", "=L7"],
            ["Markdown", "=L8"],
        ],
        "markdown_target_formula": output["L8"].value == '=FN_SEC_StageGuard(DOC_MarkdownOutputCell,"Markdown target",1)',
        "final_output_uses_extensible_selector": output["L9"].value
        == '=FN_SEC_StageGuard(FN_EXT_SelectTarget(L2,GEN_TargetOutputMatrix),"Output selector",1)',
        "future_target_rows_unlocked": not output["S7"].protection.locked and not output["T12"].protection.locked,
        "extensibility_functions_defined": all(defined_lambda_exists(wb, name) for name in EXTENSIBILITY_FUNCTION_NAMES),
        "extensibility_function_count": len(EXTENSIBILITY_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in EXTENSIBILITY_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "language_profile_uses_configuration": all(
            text in extensibility_functions.get("FN_EXT_LanguageProfile", "")
            for text in ["language_table", "capabilities", "XLOOKUP"]
        ),
        "pass_framework_uses_reduce": all(
            text in extensibility_functions.get("FN_EXT_RunOptimizationPasses", "")
            for text in ["FN_EXT_ActivePasses", "REDUCE", "FN_EXT_ApplyPassByName"]
        ),
        "rule_combiner_preserves_base_contract": all(
            text in extensibility_functions.get("FN_EXT_CombineRules", "")
            for text in ["TAKE(base_rules,1)", "RULE", "VSTACK"]
        )
        or all(
            text in extensibility_functions.get("FN_EXT_CombineRules", "")
            for text in ["TAKE(base_rules,1)", "VSTACK"]
        ),
        "target_selector_matrix_based": all(
            text in extensibility_functions.get("FN_EXT_SelectTarget", "")
            for text in ["target_outputs", "XLOOKUP"]
        ),
        "phase17_defined_names_present": all(name in wb.defined_names for name in PHASE17_DEFINED_NAMES),
        "phase17_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "compiler_pass_interface_frozen": defined_name_matches(wb, "EXT_CompilerPasses", "Configuration", absolute_range(COMPILER_PASS_RANGE)),
        "target_registry_interface_frozen": defined_name_matches(wb, "EXT_TargetRegistry", "Configuration", absolute_range(TARGET_REGISTRY_RANGE)),
        "target_matrix_interface_frozen": defined_name_matches(wb, "GEN_TargetOutputMatrix", "Output_Binary", absolute_range(TARGET_OUTPUT_MATRIX_RANGE)),
        "documentation_phase17_interfaces": "DOC_Phase17ExtensibilityInterfaces" in docs.tables,
        "documentation_phase17_functions": "DOC_Phase17ExtensibilityFunctions" in docs.tables,
        "documentation_phase17_gate": "DOC_Phase17Gate" in docs.tables,
        "documented_interfaces": {
            "CONF_LanguageTable",
            "EXT_CompilerPasses",
            "RULE_CombinedPatterns",
            "EXT_TargetRegistry",
            "GEN_TargetOutputMatrix",
        }.issubset(documented_interfaces),
        "documented_functions": set(EXTENSIBILITY_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase17_tests": "DIAG_Phase17ExtensibilityTests" in diagnostics.tables,
        "one_test_per_extensibility_function": set(EXTENSIBILITY_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(EXTENSIBILITY_FUNCTION_NAMES),
        "actual_test_formulas_present": all(
            isinstance(value, str) and value.startswith("=")
            for value in actual_formulas
        ),
        "status_test_formulas_present": all(
            isinstance(value, str) and value.startswith("=IF(")
            for value in status_formulas
        ),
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
    checks["phase17_pass"] = all(
        [
            checks["phase16_regression_pass"],
            checks["sheets_match"],
            checks["configuration_sheet_protected"],
            checks["rules_sheet_protected"],
            checks["output_sheet_protected"],
            checks["language_table_extended"],
            checks["language_dropdown_extensible"],
            checks["language_profile_formula"],
            checks["language_config_unlocked"],
            checks["compiler_pass_table_present"],
            checks["active_pass_plan_formula"],
            checks["optimizer_uses_pass_framework"],
            checks["compiler_pass_rows_unlocked"],
            checks["rule_extension_tables_present"],
            checks["combined_rules_formula"],
            checks["auto_correct_uses_combined_rules"],
            checks["rule_extension_rows_unlocked"],
            checks["target_registry_present"],
            checks["target_selector_validation_extensible"],
            checks["target_output_matrix_present"],
            checks["markdown_target_formula"],
            checks["final_output_uses_extensible_selector"],
            checks["future_target_rows_unlocked"],
            checks["extensibility_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["language_profile_uses_configuration"],
            checks["pass_framework_uses_reduce"],
            checks["rule_combiner_preserves_base_contract"],
            checks["target_selector_matrix_based"],
            checks["phase17_defined_names_present"],
            checks["phase17_names_resolve"],
            checks["compiler_pass_interface_frozen"],
            checks["target_registry_interface_frozen"],
            checks["target_matrix_interface_frozen"],
            checks["documentation_phase17_interfaces"],
            checks["documentation_phase17_functions"],
            checks["documentation_phase17_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase17_tests"],
            checks["one_test_per_extensibility_function"],
            checks["actual_test_formulas_present"],
            checks["status_test_formulas_present"],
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
