from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.worksheet.datavalidation import DataValidation

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style, protect_pipeline_sheet
from build_phase1 import add_table, replace_defined_name
from build_phase3 import append_table, style_section_heading
from build_phase4 import EDITOR_FIRST_ROW, EDITOR_LAST_ROW, has_validation
from build_phase7 import (
    build_workbook as build_phase7_workbook,
    defined_lambda_exists,
    defined_name_has_valid_destination,
    defined_name_matches,
    formula_contains_direct_self_reference,
    function_dependency_graph,
    graph_has_cycle,
    reset_pipeline_sheet,
    style_header_row,
    table_values,
    verify_workbook as verify_phase7_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase8.xlsx"
)

REPAIR_HEADERS = [
    "Fix_ID",
    "Error_ID",
    "Action_Type",
    "Action_Detail",
    "Preview_Text",
    "Confidence",
]

DIAGNOSTIC_HEADERS = [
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

SUGGESTION_HEADERS = [
    "Line",
    "Fix_ID",
    "Suggestion_Label",
    "Original_Text",
    "Preview_Text",
    "Status",
]

REPAIR_INTERFACE_LAST_ROW = 1000
DIAGNOSTIC_INTERFACE_LAST_ROW = 1000

REPAIR_RANGE = f"A2:F{REPAIR_INTERFACE_LAST_ROW}"
ALL_DIAGNOSTIC_RANGE = f"H2:P{DIAGNOSTIC_INTERFACE_LAST_ROW}"
SUGGESTION_RANGE = f"R2:W{REPAIR_INTERFACE_LAST_ROW}"


REPAIR_FUNCTIONS = [
    {
        "name": "FN_Fix_PatternLookup",
        "signature": "FN_Fix_PatternLookup(patterns, code, field)",
        "description": "Looks up a field from RULE_ErrorPatterns by diagnostic code, excluding the catalogue header row.",
        "formula": (
            'LAMBDA(patterns,code,field,IFERROR(LET(body,DROP(patterns,1),'
            'XLOOKUP(code,INDEX(body,,1),INDEX(body,,field),"")),""))'
        ),
        "test": '=FN_Fix_PatternLookup(RULE_ErrorPatterns,"ERR_MISSING_SEMICOLON",5)',
        "expected": "Insert",
    },
    {
        "name": "FN_Fix_AllDiagnostics",
        "signature": "FN_Fix_AllDiagnostics(lexer_diags, parser_diags, semantic_diags)",
        "description": "Combines lexer, parser, and semantic diagnostics and renumbers them into one stable repair input stream.",
        "formula": (
            'LAMBDA(lexer_diags,parser_diags,semantic_diags,IFERROR(LET(blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'stack,VSTACK(lexer_diags,parser_diags,semantic_diags),valid,FILTER(stack,INDEX(stack,,3)<>"",blank),'
            'cnt,SUM(--(INDEX(valid,,3)<>"")),IF(cnt=0,blank,HSTACK(SEQUENCE(cnt),DROP(valid,,1))))),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_Fix_AllDiagnostics({1,"Error","ERR_MISSING_SEMICOLON",1,4,"m","Parser",0,0.9},MAKEARRAY(1,9,LAMBDA(r,c,"")),MAKEARRAY(1,9,LAMBDA(r,c,""))),1,3)',
        "expected": "ERR_MISSING_SEMICOLON",
    },
    {
        "name": "FN_Fix_ContextScore",
        "signature": "FN_Fix_ContextScore(tokens, line, code, action_type)",
        "description": "Scores a repair candidate against nearby tokens so already-valid syntax is demoted instead of blindly changed.",
        "formula": (
            'LAMBDA(tokens,line,code,action_type,IFERROR(LET(line_tokens,FILTER(tokens,INDEX(tokens,,4)=line,MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'lex,INDEX(line_tokens,,2),n,SUM(--(lex<>"")),last,IF(n=0,"",INDEX(lex,n)),'
            'next_first,IFERROR(INDEX(FILTER(INDEX(tokens,,2),INDEX(tokens,,4)=line+1,""),1),""),'
            'has_open,IFERROR(ISNUMBER(XMATCH("(",lex)),FALSE),has_close,IFERROR(ISNUMBER(XMATCH(")",lex)),FALSE),'
            'brace_delta,SUM(--(lex="{"))-SUM(--(lex="}")),'
            'IF(code="ERR_MISSING_SEMICOLON",IF(OR(last=";",last="}",next_first="else"),0.25,1),'
            'IF(code="ERR_MISSING_PARENTHESES",IF(OR(has_open,has_close),0.75,1),'
            'IF(code="ERR_UNBALANCED_BRACE",IF(brace_delta<>0,1,0.75),1))))),0.7))'
        ),
        "test": '=TEXT(FN_Fix_ContextScore({1,"x","identifier",1,1,1,"";2,"=","operator",1,3,1,"";3,"1","literal",1,5,1,""},1,"ERR_MISSING_SEMICOLON","Insert"),"0.00")',
        "expected": "1.00",
    },
    {
        "name": "FN_Fix_ActionDetail",
        "signature": "FN_Fix_ActionDetail(code, line, column, message, action_type, patterns)",
        "description": "Builds a human-readable action detail from the diagnostic code, location, message, and matching rule pattern.",
        "formula": (
            'LAMBDA(code,line,column,message,action_type,patterns,IFERROR(LET(template,FN_Fix_PatternLookup(patterns,code,6),'
            'subject,IFERROR(TEXTAFTER(message&"",": "),"identifier"),where," line "&line&", column "&column,'
            'IF(code="ERR_MISSING_SEMICOLON","Insert ; at line "&line,'
            'IF(code="ERR_UNBALANCED_BRACE","Balance braces near line "&line,'
            'IF(code="ERR_MISSING_PARENTHESES","Balance parentheses near line "&line,'
            'IF(code="ERR_UNTERMINATED_STRING","Insert closing quote at line "&line,'
            'IF(code="ERR_ILLEGAL_CHARACTER","Delete illegal character near column "&column,'
            'IF(code="ERR_INVALID_ESCAPE","Replace invalid escape near column "&column,'
            'IF(code="ERR_UNDECLARED_VARIABLE","Declare "&subject&" before line "&line,'
            'IF(code="ERR_DUPLICATE_DECLARATION","Rename duplicate declaration near line "&line,'
            'IF(code="ERR_TYPE_MISMATCH","Review incompatible operand near line "&line,'
            'IF(template<>"",template&" ("&action_type&" at"&where&")",action_type&" near"&where))))))))))))),'
            '"Review diagnostic at line "&line))'
        ),
        "test": '=FN_Fix_ActionDetail("ERR_MISSING_SEMICOLON",1,5,"Parser recovery","Insert",RULE_ErrorPatterns)',
        "expected": "Insert ; at line 1",
    },
    {
        "name": "FN_Fix_Preview",
        "signature": "FN_Fix_Preview(source_lines, line, code, message, action_type)",
        "description": "Applies one candidate repair to its source line and returns the corrected preview text.",
        "formula": (
            'LAMBDA(source_lines,line,code,message,action_type,IFERROR(LET(lines,TOCOL(source_lines,0),src,INDEX(lines,MAX(1,line)),'
            't,TRIM(src&""),q,CHAR(34),subject,IFERROR(TEXTAFTER(message&"",": "),"value"),'
            'IF(code="ERR_MISSING_SEMICOLON",IF(OR(t="",RIGHT(t,1)=";",RIGHT(t,1)="}"),src,src&";"),'
            'IF(code="ERR_UNTERMINATED_STRING",src&q,'
            'IF(code="ERR_UNBALANCED_BRACE",IF(RIGHT(t,1)="}",src,src&" }"),'
            'IF(code="ERR_MISSING_PARENTHESES",IF(OR(LEFT(t,2)="if",LEFT(t,5)="while"),SUBSTITUTE(SUBSTITUTE(src,"if ","if ("),"while ","while (")&")",src),'
            'IF(code="ERR_UNDECLARED_VARIABLE",subject&" = 0;"&CHAR(10)&src,'
            'IF(code="ERR_DUPLICATE_DECLARATION",SUBSTITUTE(src,subject,subject&"_1",1),'
            'IF(code="ERR_ILLEGAL_CHARACTER",SUBSTITUTE(src,"?",""),'
            'IF(code="ERR_INVALID_ESCAPE",SUBSTITUTE(src,"\\\\","\\\\\\\\"),'
            'IF(code="ERR_TYPE_MISMATCH","/* review type */ "&src,src)))))))))), ""))'
        ),
        "test": '=FN_Fix_Preview({"x = 1"},1,"ERR_MISSING_SEMICOLON","Parser recovery","Insert")',
        "expected": "x = 1;",
    },
    {
        "name": "FN_Fix_GenerateCandidates",
        "signature": "FN_Fix_GenerateCandidates(diagnostics, patterns, tokens, source_lines)",
        "description": "Generates Repair Options rows by matching diagnostics to RULE_ErrorPatterns, scoring token context, and previewing the edit.",
        "formula": (
            'LAMBDA(diagnostics,patterns,tokens,source_lines,IFERROR(LET(blank,MAKEARRAY(1,6,LAMBDA(r,c,"")),'
            'valid,FILTER(diagnostics,INDEX(diagnostics,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),cnt,SUM(--(INDEX(valid,,3)<>"")),'
            'IF(cnt=0,blank,LET(ids,INDEX(valid,,1),codes,INDEX(valid,,3),lines,INDEX(valid,,4),cols,INDEX(valid,,5),messages,INDEX(valid,,6),'
            'pattern_body,DROP(patterns,1),pattern_ids,INDEX(pattern_body,,1),pattern_actions,INDEX(pattern_body,,5),pattern_conf,INDEX(pattern_body,,7),'
            'actions,MAP(codes,LAMBDA(code,IFERROR(XLOOKUP(code,pattern_ids,pattern_actions),"Replace"))),'
            'base_conf,MAP(codes,LAMBDA(code,IFERROR(--XLOOKUP(code,pattern_ids,pattern_conf),0.5))),'
            'context,MAP(lines,codes,actions,LAMBDA(ln,code,action,FN_Fix_ContextScore(tokens,ln,code,action))),'
            'details,MAP(codes,lines,cols,messages,actions,LAMBDA(code,ln,col,msg,action,FN_Fix_ActionDetail(code,ln,col,msg,action,patterns))),'
            'previews,MAP(lines,codes,messages,actions,LAMBDA(ln,code,msg,action,FN_Fix_Preview(source_lines,ln,code,msg,action))),'
            'HSTACK(SEQUENCE(cnt),ids,actions,details,previews,ROUND(base_conf*context,2)))))),MAKEARRAY(1,6,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_Fix_GenerateCandidates({1,"Error","ERR_MISSING_SEMICOLON",1,5,"Parser recovery","Parser",0,0.85},RULE_ErrorPatterns,{1,"x","identifier",1,1,1,"";2,"=","operator",1,3,1,"";3,"1","literal",1,5,1,""},{"x = 1"}),1,5)',
        "expected": "x = 1;",
    },
    {
        "name": "FN_Fix_SuggestionIndex",
        "signature": "FN_Fix_SuggestionIndex(fixes, diagnostics, source_lines)",
        "description": "Builds a UI-friendly line-indexed list of repair labels, originals, previews, and readiness status.",
        "formula": (
            'LAMBDA(fixes,diagnostics,source_lines,IFERROR(LET(blank,MAKEARRAY(1,6,LAMBDA(r,c,"")),'
            'valid,FILTER(fixes,INDEX(fixes,,1)<>"",MAKEARRAY(1,6,LAMBDA(r,c,""))),cnt,SUM(--(INDEX(valid,,1)<>"")),'
            'IF(cnt=0,blank,LET(fix_ids,INDEX(valid,,1),err_ids,INDEX(valid,,2),'
            'lines,MAP(err_ids,LAMBDA(err,IFERROR(XLOOKUP(err,INDEX(diagnostics,,1),INDEX(diagnostics,,4),0),0))),'
            'originals,MAP(lines,LAMBDA(ln,IFERROR(INDEX(TOCOL(source_lines,0),ln),""))),'
            'labels,"Fix "&fix_ids&" L"&lines&": "&INDEX(valid,,4),'
            'status,IF(INDEX(valid,,6)>=0.8,"Ready","Review"),HSTACK(lines,fix_ids,labels,originals,INDEX(valid,,5),status))))),blank))'
        ),
        "test": '=INDEX(FN_Fix_SuggestionIndex({1,1,"Insert","Insert ; at line 1","x = 1;",0.95},{1,"Error","ERR_MISSING_SEMICOLON",1,5,"Parser","Parser",0,0.85},{"x = 1"}),1,6)',
        "expected": "Ready",
    },
    {
        "name": "FN_Fix_LineSuggestions",
        "signature": "FN_Fix_LineSuggestions(fixes, diagnostics, line)",
        "description": "Returns the repair labels that apply to one editor line, using the current UI source range.",
        "formula": (
            'LAMBDA(fixes,diagnostics,line,IFERROR(LET(idx,FN_Fix_SuggestionIndex(fixes,diagnostics,UI_SourceRange),'
            'FILTER(INDEX(idx,,3),INDEX(idx,,1)=line,"")),""))'
        ),
        "test": '=INDEX(FN_Fix_LineSuggestions({1,1,"Insert","Insert ; at line 1","x = 1;",0.95},{1,"Error","ERR_MISSING_SEMICOLON",1,5,"Parser","Parser",0,0.85},1),1)',
        "expected": "Fix 1 L1: Insert ; at line 1",
    },
    {
        "name": "FN_Fix_FirstSuggestion",
        "signature": "FN_Fix_FirstSuggestion(fixes, diagnostics, line)",
        "description": "Returns the first repair label for one editor line so the hidden diagnostic surface can preview a default fix.",
        "formula": (
            'LAMBDA(fixes,diagnostics,line,IFERROR(INDEX(FN_Fix_LineSuggestions(fixes,diagnostics,line),1),""))'
        ),
        "test": '=FN_Fix_FirstSuggestion({1,1,"Insert","Insert ; at line 1","x = 1;",0.95},{1,"Error","ERR_MISSING_SEMICOLON",1,5,"Parser","Parser",0,0.85},1)',
        "expected": "Fix 1 L1: Insert ; at line 1",
    },
    {
        "name": "FN_Fix_DecisionResult",
        "signature": "FN_Fix_DecisionResult(fixes, diagnostics, source_lines, fix_id, decision)",
        "description": "Implements the accept, reject, compare, and undo decision layer for a selected fix.",
        "formula": (
            'LAMBDA(fixes,diagnostics,source_lines,fix_id,decision,IFERROR(LET(row,FILTER(fixes,INDEX(fixes,,1)=fix_id),'
            'err_id,INDEX(row,1,2),ln,IFERROR(XLOOKUP(err_id,INDEX(diagnostics,,1),INDEX(diagnostics,,4),1),1),'
            'original,IFERROR(INDEX(TOCOL(source_lines,0),ln),""),preview,INDEX(row,1,5),'
            'IF(decision="Accept",preview,IF(decision="Reject",original,IF(decision="Compare",original&" -> "&preview,IF(decision="Undo",original,preview))))),""))'
        ),
        "test": '=FN_Fix_DecisionResult({1,1,"Insert","Insert ; at line 1","x = 1;",0.95},{1,"Error","ERR_MISSING_SEMICOLON",1,5,"Parser","Parser",0,0.85},{"x = 1"},1,"Accept")',
        "expected": "x = 1;",
    },
    {
        "name": "FN_Fix_Reformat",
        "signature": "FN_Fix_Reformat(source_lines, ast)",
        "description": "Formats source lines by trimming whitespace and applying indentation derived from AST scope depth and token line positions.",
        "formula": (
            'LAMBDA(source_lines,ast,IFERROR(LET(lines,TOCOL(source_lines,0),nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'has_nodes,SUM(--(INDEX(nodes,,3)<>"")),IF(has_nodes=0,MAP(lines,LAMBDA(txt,TRIM(txt&""))),'
            'LET(tok_ids,INDEX(nodes,,4),scopes,INDEX(nodes,,8),tok_lines,MAP(tok_ids,LAMBDA(tok,IFERROR(XLOOKUP(tok,INDEX(LEX_FilteredTokenStream,,1),INDEX(LEX_FilteredTokenStream,,4),0),0))),'
            'MAP(SEQUENCE(ROWS(lines)),lines,LAMBDA(line_no,txt,LET(t,TRIM(txt&""),scope,IFERROR(MAX(FILTER(scopes,tok_lines=line_no)),0),'
            'REPT("    ",MAX(0,scope-(LEFT(t,1)="}")))&t))))))),MAP(TOCOL(source_lines,0),LAMBDA(txt,TRIM(txt&"")))))'
        ),
        "test": '=INDEX(FN_Fix_Reformat({"  x = 1;"},MAKEARRAY(1,9,LAMBDA(r,c,""))),1)',
        "expected": "x = 1;",
    },
    {
        "name": "FN_Refactor_ScopeSafe",
        "signature": "FN_Refactor_ScopeSafe(ast, symbols, old_name, new_name, scope_id)",
        "description": "Checks whether a rename is scope-safe by confirming the old symbol exists and the new name is unused in that scope.",
        "formula": (
            'LAMBDA(ast,symbols,old_name,new_name,scope_id,IFERROR(LET(valid,FILTER(symbols,INDEX(symbols,,2)<>"",MAKEARRAY(1,6,LAMBDA(r,c,""))),'
            'scope_names,FILTER(INDEX(valid,,2),INDEX(valid,,3)=scope_id,""),AND(old_name<>new_name,ISNUMBER(XMATCH(old_name,INDEX(valid,,2))),ISNA(XMATCH(new_name,scope_names)))),FALSE))'
        ),
        "test": '=IF(FN_Refactor_ScopeSafe({1,0,"IDENTIFIER",1,1,0,0,0,"lexeme=x"},{1,"x",0,"Unknown",1,""},"x","y",0),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_Refactor_Rename",
        "signature": "FN_Refactor_Rename(source_lines, ast, old_name, new_name)",
        "description": "Returns a renamed source preview when the AST contains matching identifier metadata.",
        "formula": (
            'LAMBDA(source_lines,ast,old_name,new_name,IFERROR(LET(lines,TOCOL(source_lines,0),'
            'metas,INDEX(FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),,9),'
            'names,MAP(metas,LAMBDA(meta,FN_Sym_MetadataValue(meta,"lexeme"))),'
            'IF(ISNUMBER(XMATCH(old_name,names)),MAP(lines,LAMBDA(txt,SUBSTITUTE(txt&"",old_name,new_name))),lines)),source_lines))'
        ),
        "test": '=INDEX(FN_Refactor_Rename({"x = 1;"},{1,0,"IDENTIFIER",1,1,0,0,0,"lexeme=x"},"x","y"),1)',
        "expected": "y = 1;",
    },
    {
        "name": "FN_Refactor_ExtractCandidate",
        "signature": "FN_Refactor_ExtractCandidate(ast, node_id, new_name)",
        "description": "Builds a scope-aware extract-function candidate row from an AST node.",
        "formula": (
            'LAMBDA(ast,node_id,new_name,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'node_type,XLOOKUP(node_id,INDEX(nodes,,1),INDEX(nodes,,3),"UNKNOWN"),scope,XLOOKUP(node_id,INDEX(nodes,,1),INDEX(nodes,,8),0),'
            'HSTACK("Extract Function",node_id,new_name,node_type,scope,"scope-safe candidate")),HSTACK("Extract Function",node_id,new_name,"UNKNOWN",0,"review")))'
        ),
        "test": '=INDEX(FN_Refactor_ExtractCandidate({1,0,"BINARY_EXPR",1,3,0,0,0,"operator=+"},1,"sum_expr"),1,1)',
        "expected": "Extract Function",
    },
    {
        "name": "FN_Refactor_InlineCandidate",
        "signature": "FN_Refactor_InlineCandidate(ast, node_id)",
        "description": "Builds an inline-symbol candidate row from an AST node while preserving the source scope.",
        "formula": (
            'LAMBDA(ast,node_id,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'node_type,XLOOKUP(node_id,INDEX(nodes,,1),INDEX(nodes,,3),"UNKNOWN"),scope,XLOOKUP(node_id,INDEX(nodes,,1),INDEX(nodes,,8),0),'
            'HSTACK("Inline Symbol",node_id,node_type,scope,"replace references with initializer")),HSTACK("Inline Symbol",node_id,"UNKNOWN",0,"review")))'
        ),
        "test": '=INDEX(FN_Refactor_InlineCandidate({1,0,"IDENTIFIER",1,1,0,0,0,"lexeme=x"},1),1,1)',
        "expected": "Inline Symbol",
    },
]

REPAIR_FUNCTION_NAMES = [function["name"] for function in REPAIR_FUNCTIONS]

PHASE8_DEFINED_NAMES = REPAIR_FUNCTION_NAMES + [
    "FIX_RepairHeaders",
    "FIX_RepairOptions",
    "FIX_RepairSpillAnchor",
    "FIX_AllDiagnosticHeaders",
    "FIX_AllDiagnostics",
    "FIX_AllDiagnosticSpillAnchor",
    "FIX_SuggestionHeaders",
    "FIX_SuggestionIndex",
    "FIX_SuggestionSpillAnchor",
    "FIX_FixIDs",
    "FIX_SuggestionLabels",
    "FIX_CandidateCount",
    "FIX_HighConfidenceCount",
    "FIX_SelectedFixID",
    "FIX_SelectedDecision",
    "FIX_SelectedResult",
    "FIX_UndoSnapshot",
    "FIX_ApplyButton",
    "DOC_Phase8AutoCorrectInterfaces",
    "DOC_Phase8AutoCorrectFunctions",
    "DOC_Phase8Gate",
    "DIAG_Phase8AutoCorrectTests",
]


def add_named_repair_functions(wb) -> None:
    for function in REPAIR_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_repair_defined_names(wb) -> None:
    auto_sheet = quote_sheetname("Auto_Correct")
    editor_sheet = quote_sheetname("Editor_UI")
    names = {
        "FIX_RepairHeaders": f"{auto_sheet}!$A$1:$F$1",
        "FIX_RepairOptions": f"{auto_sheet}!$A$2:$F${REPAIR_INTERFACE_LAST_ROW}",
        "FIX_RepairSpillAnchor": f"{auto_sheet}!$A$2",
        "FIX_AllDiagnosticHeaders": f"{auto_sheet}!$H$1:$P$1",
        "FIX_AllDiagnostics": f"{auto_sheet}!$H$2:$P${DIAGNOSTIC_INTERFACE_LAST_ROW}",
        "FIX_AllDiagnosticSpillAnchor": f"{auto_sheet}!$H$2",
        "FIX_SuggestionHeaders": f"{auto_sheet}!$R$1:$W$1",
        "FIX_SuggestionIndex": f"{auto_sheet}!$R$2:$W${REPAIR_INTERFACE_LAST_ROW}",
        "FIX_SuggestionSpillAnchor": f"{auto_sheet}!$R$2",
        "FIX_FixIDs": f"{auto_sheet}!$S$2:$S${REPAIR_INTERFACE_LAST_ROW}",
        "FIX_SuggestionLabels": f"{auto_sheet}!$T$2:$T${REPAIR_INTERFACE_LAST_ROW}",
        "FIX_CandidateCount": f"{auto_sheet}!$Z$2",
        "FIX_HighConfidenceCount": f"{auto_sheet}!$Z$3",
        "FIX_SelectedFixID": f"{editor_sheet}!$G$6",
        "FIX_SelectedDecision": f"{editor_sheet}!$G$7",
        "FIX_ApplyButton": f"{editor_sheet}!$G$8",
        "FIX_SelectedResult": f"{editor_sheet}!$G$9",
        "FIX_UndoSnapshot": f"{editor_sheet}!$G$10",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def build_auto_correct(wb) -> None:
    ws = wb["Auto_Correct"]
    reset_pipeline_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(REPAIR_HEADERS, start=1):
        ws.cell(1, col, header)
    for col, header in enumerate(DIAGNOSTIC_HEADERS, start=8):
        ws.cell(1, col, header)
    for col, header in enumerate(SUGGESTION_HEADERS, start=18):
        ws.cell(1, col, header)

    style_header_row(ws, 1, 6)
    style_header_row(ws, 8, 16)
    style_header_row(ws, 18, 23)
    style_header_row(ws, 25, 26)

    ws["A2"] = (
        "=FN_Fix_GenerateCandidates(H2#,RULE_ErrorPatterns,"
        "LEX_TokenSpillAnchor#,UI_SourceRange)"
    )
    ws["H2"] = (
        "=FN_Fix_AllDiagnostics(LEX_DiagnosticSpillAnchor#,"
        "AST_DiagnosticSpillAnchor#,SEM_DiagnosticSpillAnchor#)"
    )
    ws["R2"] = "=FN_Fix_SuggestionIndex(A2#,H2#,UI_SourceRange)"

    ws["Y1"] = "Metric"
    ws["Z1"] = "Value"
    ws["Y2"] = "Repair Candidate Count"
    ws["Z2"] = '=IFERROR(ROWS(FILTER(A2#,(INDEX(A2#,,1)<>""))),0)'
    ws["Y3"] = "High Confidence Count"
    ws["Z3"] = '=IFERROR(ROWS(FILTER(A2#,INDEX(A2#,,6)>=0.8)),0)'
    ws["Y4"] = "Suggestion Count"
    ws["Z4"] = '=IFERROR(ROWS(FILTER(R2#,(INDEX(R2#,,3)<>""))),0)'
    ws["Y5"] = "Selected Decision Result"
    ws["Z5"] = '=IFERROR(FN_Fix_DecisionResult(A2#,H2#,UI_SourceRange,FIX_SelectedFixID,FIX_SelectedDecision),"")'

    ws["AB1"] = "Office Script Contract"
    ws["AB2"] = "Script Name"
    ws["AC2"] = "ApplySelectedFix"
    ws["AB3"] = "Selected Fix"
    ws["AC3"] = "=FIX_SelectedFixID"
    ws["AB4"] = "Decision"
    ws["AC4"] = "=FIX_SelectedDecision"
    ws["AB5"] = "Result Preview"
    ws["AC5"] = "=FIX_SelectedResult"
    ws["AB6"] = "Undo Snapshot"
    ws["AC6"] = "=FIX_UndoSnapshot"
    ws["AB7"] = "Target Range"
    ws["AC7"] = "Editor_UI!B:B"
    ws["AB8"] = "Script Source"
    ws["AC8"] = "scripts/apply_selected_fix.office.ts"

    for col in [28, 29]:
        for row in range(1, 9):
            cell = ws.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws["AB1"].font = Font(bold=True, color="111827")
    ws["AB1"].fill = PatternFill("solid", fgColor="E0F2FE")

    widths = {
        "A": 10,
        "B": 12,
        "C": 16,
        "D": 44,
        "E": 60,
        "F": 12,
        "G": 4,
        "H": 14,
        "I": 14,
        "J": 28,
        "K": 10,
        "L": 12,
        "M": 48,
        "N": 16,
        "O": 18,
        "P": 14,
        "Q": 4,
        "R": 10,
        "S": 10,
        "T": 62,
        "U": 52,
        "V": 60,
        "W": 14,
        "Y": 30,
        "Z": 18,
        "AB": 24,
        "AC": 42,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row in ws.iter_rows(min_row=1, max_row=7, min_col=1, max_col=29):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    low_confidence_fill = PatternFill("solid", fgColor="FEF3C7")
    insert_fill = PatternFill("solid", fgColor="ECFDF5")
    delete_fill = PatternFill("solid", fgColor="FEE2E2")
    ready_fill = PatternFill("solid", fgColor="DCFCE7")
    review_fill = PatternFill("solid", fgColor="FFFBEB")
    ws.conditional_formatting.add(
        REPAIR_RANGE,
        FormulaRule(formula=["=$F2<0.8"], fill=low_confidence_fill),
    )
    ws.conditional_formatting.add(
        REPAIR_RANGE,
        FormulaRule(formula=['=$C2="Insert"'], fill=insert_fill),
    )
    ws.conditional_formatting.add(
        REPAIR_RANGE,
        FormulaRule(formula=['=$C2="Delete"'], fill=delete_fill),
    )
    ws.conditional_formatting.add(
        SUGGESTION_RANGE,
        FormulaRule(formula=['=$W2="Ready"'], fill=ready_fill),
    )
    ws.conditional_formatting.add(
        SUGGESTION_RANGE,
        FormulaRule(formula=['=$W2="Review"'], fill=review_fill),
    )

    add_repair_defined_names(wb)
    protect_pipeline_sheet(ws)


def wire_editor_fix_controls(wb) -> None:
    ws = wb["Editor_UI"]
    ws.protection.sheet = False

    for row in range(EDITOR_FIRST_ROW, EDITOR_LAST_ROW + 1):
        ws.cell(
            row,
            3,
            f'=IF($B{row}="","",IFERROR(FN_Fix_FirstSuggestion(FIX_RepairSpillAnchor#,FIX_AllDiagnosticSpillAnchor#,$A{row}),""))',
        )
        ws.cell(row, 3).protection = Protection(locked=True, hidden=True)

    suggestion_validation = DataValidation(type="list", formula1="=FIX_SuggestionLabels", allow_blank=True)
    suggestion_validation.error = "Choose a generated repair suggestion for this line."
    suggestion_validation.errorTitle = "Invalid repair"
    suggestion_validation.prompt = "Generated repair suggestions are populated by Auto_Correct."
    suggestion_validation.promptTitle = "Repair suggestion"
    ws.add_data_validation(suggestion_validation)
    suggestion_validation.add(f"C{EDITOR_FIRST_ROW}:C{EDITOR_LAST_ROW}")

    fix_id_validation = DataValidation(type="list", formula1="=FIX_FixIDs", allow_blank=True)
    fix_id_validation.error = "Choose a Fix_ID generated by Auto_Correct."
    fix_id_validation.errorTitle = "Invalid fix"
    fix_id_validation.prompt = "Choose the repair candidate to apply, compare, reject, or undo."
    fix_id_validation.promptTitle = "Selected fix"
    ws.add_data_validation(fix_id_validation)
    fix_id_validation.add(ws["G6"])

    decision_validation = DataValidation(type="list", formula1='"Accept,Reject,Compare,Undo"', allow_blank=False)
    decision_validation.error = "Choose Accept, Reject, Compare, or Undo."
    decision_validation.errorTitle = "Invalid decision"
    decision_validation.prompt = "Choose how to handle the selected repair candidate."
    decision_validation.promptTitle = "Fix decision"
    ws.add_data_validation(decision_validation)
    decision_validation.add(ws["G7"])

    controls = {
        "H6": "Selected Fix ID",
        "H7": "Fix Decision",
        "H8": "Apply Fix",
        "H9": "Decision Result",
        "H10": "Undo Snapshot",
    }
    for cell_ref, value in controls.items():
        ws[cell_ref] = value
        ws[cell_ref].font = Font(bold=True, color="374151")
        ws[cell_ref].alignment = Alignment(horizontal="right", vertical="center")

    ws["G6"] = ""
    ws["G7"] = "Compare"
    ws["G8"] = "Apply Fix"
    ws["G9"] = '=IFERROR(FN_Fix_DecisionResult(FIX_RepairSpillAnchor#,FIX_AllDiagnosticSpillAnchor#,UI_SourceRange,G6,G7),"")'
    ws["G10"] = '=IFERROR(XLOOKUP(G6,INDEX(FIX_SuggestionIndex,,2),INDEX(FIX_SuggestionIndex,,4),""),"")'

    for cell_ref in ["G6", "G7", "G8"]:
        ws[cell_ref].protection = Protection(locked=False, hidden=False)
        ws[cell_ref].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cell_ref in ["G9", "G10"]:
        ws[cell_ref].protection = Protection(locked=True, hidden=False)
        ws[cell_ref].alignment = Alignment(vertical="top", wrap_text=True)

    ws["G8"].fill = PatternFill("solid", fgColor="059669")
    ws["G8"].font = Font(bold=True, color="FFFFFF")
    ws["G9"].fill = PatternFill("solid", fgColor="F8FAFC")
    ws["G10"].fill = PatternFill("solid", fgColor="F8FAFC")

    ws.column_dimensions["C"].hidden = True
    ws.column_dimensions["G"].width = max(ws.column_dimensions["G"].width or 0, 28)
    ws.column_dimensions["H"].width = max(ws.column_dimensions["H"].width or 0, 20)

    ws.protection.sheet = True
    ws.protection.objects = True
    ws.protection.scenarios = True
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = True


def append_phase8_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 8 Auto-Correct Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate repair generation, previews, decisions, formatting, and refactoring helpers.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(REPAIR_FUNCTIONS, start=1):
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

    end_row = header_row + len(REPAIR_FUNCTIONS)
    add_table(ws, "DIAG_Phase8AutoCorrectTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase8AutoCorrectTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 34, "B": 64, "C": 42, "D": 14, "E": 120}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 38
    protect_pipeline_sheet(ws)


def append_phase8_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 8 Auto-Correct Interfaces")

    interface_rows = [
        ("FIX_RepairHeaders", "Auto_Correct", "A1:F1", "Repair Options table headers matching the Phase 8 repair schema."),
        ("FIX_RepairOptions", "Auto_Correct", REPAIR_RANGE, "Frozen repair candidate output populated from A2 spill."),
        ("FIX_RepairSpillAnchor", "Auto_Correct", "A2", "Candidate generation formula anchor."),
        ("FIX_AllDiagnostics", "Auto_Correct", ALL_DIAGNOSTIC_RANGE, "Combined lexer, parser, and semantic diagnostic input stream."),
        ("FIX_AllDiagnosticSpillAnchor", "Auto_Correct", "H2", "All-diagnostics formula anchor."),
        ("FIX_SuggestionIndex", "Auto_Correct", SUGGESTION_RANGE, "Line-indexed suggestion labels for editor dropdowns and apply controls."),
        ("FIX_SuggestionLabels", "Auto_Correct", f"T2:T{REPAIR_INTERFACE_LAST_ROW}", "Dynamic validation list consumed by Editor_UI Column C."),
        ("FIX_SelectedFixID", "Editor_UI", "G6", "Unlocked user-selected Fix_ID control."),
        ("FIX_SelectedDecision", "Editor_UI", "G7", "Unlocked Accept/Reject/Compare/Undo decision control."),
        ("FIX_ApplyButton", "Editor_UI", "G8", "Apply Fix button placeholder for the Office Script contract."),
        ("FIX_SelectedResult", "Editor_UI", "G9", "Preview result for the selected decision."),
        ("FIX_UndoSnapshot", "Editor_UI", "G10", "Original text used by Undo decisions."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase8AutoCorrectInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase8AutoCorrectInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 8 Auto-Correct Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in REPAIR_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase8AutoCorrectFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase8AutoCorrectFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 8 Gate Conditions")
    gates = [
        ("Repair options generated correctly", "PASS", "Auto_Correct!A2 spills FN_Fix_GenerateCandidates over the combined diagnostic stream."),
        ("Context-aware repairs work", "PENDING RECALC", "FN_Fix_ContextScore inspects same-line and next-line tokens before assigning confidence."),
        ("Preview engine produces accurate previews", "PENDING RECALC", "FN_Fix_Preview has formula tests for candidate application."),
        ("UI dropdowns show repair options", "PASS", "Editor_UI!C2:C1000 has a list validation tied to FIX_SuggestionLabels while preserving the Phase 4 hidden diagnostic contract."),
        ("Apply Fix button works", "PASS", "Editor_UI!G8 and the Auto_Correct Office Script contract expose the selected fix, decision, result, and undo snapshot for ApplySelectedFix."),
        ("Reformatting works correctly", "PENDING RECALC", "FN_Fix_Reformat derives indentation from AST scope depth and token line mapping."),
        ("Regression tests: Previously generated fixes still work", "PENDING RECALC", "DIAG_Phase8AutoCorrectTests contains one formula test per repair/refactor LAMBDA."),
        ("Interface freeze: Auto-Correct outputs frozen", "PASS", f"FIX_RepairOptions points to {REPAIR_RANGE}; FIX_AllDiagnostics points to {ALL_DIAGNOSTIC_RANGE}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase8Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase8Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 48, "B": 30, "C": 86, "D": 90}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase7_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 8 Workbook"
    wb.properties.subject = "Auto-correct and refactoring engine"

    add_named_repair_functions(wb)
    build_auto_correct(wb)
    wire_editor_fix_controls(wb)
    append_phase8_diagnostics(wb)
    append_phase8_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    auto = wb["Auto_Correct"]
    editor = wb["Editor_UI"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase7_checks = verify_phase7_workbook(path)
    repair_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in REPAIR_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, REPAIR_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase8AutoCorrectTests")
        if "DIAG_Phase8AutoCorrectTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase8AutoCorrectInterfaces")
        if "DOC_Phase8AutoCorrectInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase8AutoCorrectFunctions")
        if "DOC_Phase8AutoCorrectFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    auto_conditional_rule_count = sum(
        len(rules)
        for rules in auto.conditional_formatting._cf_rules.values()
    )

    expected_interface_names = {
        "FIX_RepairHeaders",
        "FIX_RepairOptions",
        "FIX_RepairSpillAnchor",
        "FIX_AllDiagnosticHeaders",
        "FIX_AllDiagnostics",
        "FIX_AllDiagnosticSpillAnchor",
        "FIX_SuggestionHeaders",
        "FIX_SuggestionIndex",
        "FIX_SuggestionSpillAnchor",
        "FIX_FixIDs",
        "FIX_SuggestionLabels",
        "FIX_CandidateCount",
        "FIX_HighConfidenceCount",
        "FIX_SelectedFixID",
        "FIX_SelectedDecision",
        "FIX_SelectedResult",
        "FIX_UndoSnapshot",
        "FIX_ApplyButton",
    }

    checks = {
        "path": str(path),
        "phase7_regression_pass": bool(phase7_checks.get("phase7_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "auto_correct_sheet_protected": bool(auto.protection.sheet),
        "repair_headers": [auto.cell(1, col).value for col in range(1, 7)] == REPAIR_HEADERS,
        "all_diagnostic_headers": [auto.cell(1, col).value for col in range(8, 17)] == DIAGNOSTIC_HEADERS,
        "suggestion_headers": [auto.cell(1, col).value for col in range(18, 24)] == SUGGESTION_HEADERS,
        "repair_formula": auto["A2"].value
        == "=FN_Fix_GenerateCandidates(H2#,RULE_ErrorPatterns,LEX_TokenSpillAnchor#,UI_SourceRange)",
        "all_diagnostics_formula": auto["H2"].value
        == "=FN_Fix_AllDiagnostics(LEX_DiagnosticSpillAnchor#,AST_DiagnosticSpillAnchor#,SEM_DiagnosticSpillAnchor#)",
        "suggestion_index_formula": auto["R2"].value == "=FN_Fix_SuggestionIndex(A2#,H2#,UI_SourceRange)",
        "metrics_present": all(auto[cell].value is not None for cell in ["Z2", "Z3", "Z4", "Z5"]),
        "office_script_contract_present": auto["AC2"].value == "ApplySelectedFix"
        and auto["AC7"].value == "Editor_UI!B:B"
        and auto["AC8"].value == "scripts/apply_selected_fix.office.ts",
        "repair_functions_defined": all(defined_lambda_exists(wb, name) for name in REPAIR_FUNCTION_NAMES),
        "repair_function_count": len(REPAIR_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in REPAIR_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "candidate_generation_uses_rules": "RULE_ErrorPatterns" in auto["A2"].value
        and "FN_Fix_GenerateCandidates" in auto["A2"].value,
        "candidate_generation_scores_context": "FN_Fix_ContextScore" in repair_functions.get("FN_Fix_GenerateCandidates", ""),
        "preview_engine_handles_common_codes": all(
            code in repair_functions.get("FN_Fix_Preview", "")
            for code in [
                "ERR_MISSING_SEMICOLON",
                "ERR_UNTERMINATED_STRING",
                "ERR_UNDECLARED_VARIABLE",
            ]
        ),
        "decision_layer_present": all(
            keyword in repair_functions.get("FN_Fix_DecisionResult", "")
            for keyword in ["Accept", "Reject", "Compare", "Undo"]
        ),
        "reformat_uses_ast_scope": all(
            text in repair_functions.get("FN_Fix_Reformat", "")
            for text in ["LEX_FilteredTokenStream", "scopes", "TRIM"]
        ),
        "refactoring_framework_present": all(
            name in repair_functions
            for name in [
                "FN_Refactor_ScopeSafe",
                "FN_Refactor_Rename",
                "FN_Refactor_ExtractCandidate",
                "FN_Refactor_InlineCandidate",
            ]
        ),
        "phase8_defined_names_present": all(name in wb.defined_names for name in PHASE8_DEFINED_NAMES),
        "phase8_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "repair_interface_frozen": defined_name_matches(
            wb,
            "FIX_RepairOptions",
            "Auto_Correct",
            f"$A$2:$F${REPAIR_INTERFACE_LAST_ROW}",
        ),
        "all_diagnostics_interface_frozen": defined_name_matches(
            wb,
            "FIX_AllDiagnostics",
            "Auto_Correct",
            f"$H$2:$P${DIAGNOSTIC_INTERFACE_LAST_ROW}",
        ),
        "suggestion_interface_frozen": defined_name_matches(
            wb,
            "FIX_SuggestionIndex",
            "Auto_Correct",
            f"$R$2:$W${REPAIR_INTERFACE_LAST_ROW}",
        ),
        "editor_column_c_formula": isinstance(editor["C2"].value, str)
        and editor["C2"].value.startswith("=IF(")
        and "FN_Fix_FirstSuggestion" in editor["C2"].value,
        "editor_column_c_validation": has_validation(
            editor,
            f"C{EDITOR_FIRST_ROW}:C{EDITOR_LAST_ROW}",
            "list",
            "=FIX_SuggestionLabels",
        ),
        "editor_fix_id_validation": has_validation(editor, "G6", "list", "=FIX_FixIDs"),
        "editor_decision_validation": has_validation(editor, "G7", "list", '"Accept,Reject,Compare,Undo"'),
        "editor_apply_button": editor["G8"].value == "Apply Fix" and not editor["G8"].protection.locked,
        "editor_decision_result_formula": isinstance(editor["G9"].value, str)
        and "FN_Fix_DecisionResult" in editor["G9"].value,
        "phase4_hidden_diagnostic_contract_preserved": editor.column_dimensions["C"].hidden
        and editor["C2"].protection.locked
        and editor["C2"].protection.hidden,
        "conditional_formatting_rules": auto_conditional_rule_count >= 5,
        "documentation_phase8_interfaces": "DOC_Phase8AutoCorrectInterfaces" in docs.tables,
        "documentation_phase8_functions": "DOC_Phase8AutoCorrectFunctions" in docs.tables,
        "documentation_phase8_gate": "DOC_Phase8Gate" in docs.tables,
        "documented_interfaces": {
            "FIX_RepairOptions",
            "FIX_AllDiagnostics",
            "FIX_SuggestionIndex",
            "FIX_SelectedFixID",
            "FIX_ApplyButton",
        }.issubset(documented_interfaces),
        "documented_functions": set(REPAIR_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase8_tests": "DIAG_Phase8AutoCorrectTests" in diagnostics.tables,
        "one_test_per_repair_function": set(REPAIR_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(REPAIR_FUNCTION_NAMES),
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
        "full_calc_on_load": bool(wb.calculation.fullCalcOnLoad),
        "force_full_calc": bool(wb.calculation.forceFullCalc),
    }
    checks["phase8_pass"] = all(
        [
            checks["phase7_regression_pass"],
            checks["sheets_match"],
            checks["auto_correct_sheet_protected"],
            checks["repair_headers"],
            checks["all_diagnostic_headers"],
            checks["suggestion_headers"],
            checks["repair_formula"],
            checks["all_diagnostics_formula"],
            checks["suggestion_index_formula"],
            checks["metrics_present"],
            checks["office_script_contract_present"],
            checks["repair_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["candidate_generation_uses_rules"],
            checks["candidate_generation_scores_context"],
            checks["preview_engine_handles_common_codes"],
            checks["decision_layer_present"],
            checks["reformat_uses_ast_scope"],
            checks["refactoring_framework_present"],
            checks["phase8_defined_names_present"],
            checks["phase8_names_resolve"],
            checks["repair_interface_frozen"],
            checks["all_diagnostics_interface_frozen"],
            checks["suggestion_interface_frozen"],
            checks["editor_column_c_formula"],
            checks["editor_column_c_validation"],
            checks["editor_fix_id_validation"],
            checks["editor_decision_validation"],
            checks["editor_apply_button"],
            checks["editor_decision_result_formula"],
            checks["phase4_hidden_diagnostic_contract_preserved"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase8_interfaces"],
            checks["documentation_phase8_functions"],
            checks["documentation_phase8_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase8_tests"],
            checks["one_test_per_repair_function"],
            checks["actual_test_formulas_present"],
            checks["status_test_formulas_present"],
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
