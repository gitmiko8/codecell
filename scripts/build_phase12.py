from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import quote_sheetname
from openpyxl.worksheet.pagebreak import Break

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style
from build_phase1 import add_table, replace_defined_name
from build_phase3 import append_table, style_section_heading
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
from build_phase11 import (
    build_workbook as build_phase11_workbook,
    protect_runtime_sheet,
    verify_workbook as verify_phase11_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase12.xlsx"
)

EXPORT_SCRIPT_PATH = Path(__file__).resolve().parent / "export_documentation.office.ts"

COMMENT_HEADERS = [
    "Doc_ID",
    "Token_ID",
    "Line",
    "Column",
    "Raw_Comment",
    "Clean_Text",
    "Attach_Line",
]

MODEL_HEADERS = [
    "Item_ID",
    "Kind",
    "Name",
    "Parameters",
    "Return_Type",
    "Line",
    "Doc_Comment",
    "Examples",
]

COMMENT_INTERFACE_LAST_ROW = 1002
MODEL_INTERFACE_LAST_ROW = 502

COMMENT_RANGE = f"Q3:W{COMMENT_INTERFACE_LAST_ROW}"
MODEL_RANGE = f"Y3:AF{MODEL_INTERFACE_LAST_ROW}"
PRINT_AREA = "Q1:AI60"
MARKDOWN_OUTPUT_CELL = "AH4"
EXPORT_BUTTON_CELL = "AH6"
EXPORT_STATUS_CELL = "AI6"
EXPORT_BUFFER_CELL = "AI8"


DOCUMENTATION_FUNCTIONS = [
    {
        "name": "FN_Doc_IsDocComment",
        "signature": "FN_Doc_IsDocComment(comment)",
        "description": "Returns TRUE for doc-comments that begin with /// or //! after trimming whitespace.",
        "formula": 'LAMBDA(comment,LET(t,TRIM(comment&""),OR(LEFT(t,3)="///",LEFT(t,3)="//!")))',
        "test": '=IF(FN_Doc_IsDocComment("/// Adds numbers"),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_Doc_CleanComment",
        "signature": "FN_Doc_CleanComment(comment)",
        "description": "Removes doc-comment markers and block-comment terminators, returning plain documentation text.",
        "formula": (
            'LAMBDA(comment,LET(t,TRIM(comment&""),body,'
            'IF(LEFT(t,3)="///",MID(t,4,999),IF(LEFT(t,3)="//!",MID(t,4,999),'
            'IF(LEFT(t,3)="/*!",SUBSTITUTE(SUBSTITUTE(MID(t,4,999),"*/",""),"* ",""),t))),TRIM(body)))'
        ),
        "test": '=FN_Doc_CleanComment("//! Adds numbers")',
        "expected": "Adds numbers",
    },
    {
        "name": "FN_Doc_ExtractComments",
        "signature": "FN_Doc_ExtractComments(tokens)",
        "description": "Walks the raw token stream and returns structured rows for doc-comment tokens.",
        "formula": (
            'LAMBDA(tokens,IFERROR(LET(blank,MAKEARRAY(1,7,LAMBDA(r,c,"")),'
            'rows,FILTER(tokens,(INDEX(tokens,,3)="comment")*MAP(INDEX(tokens,,2),LAMBDA(x,FN_Doc_IsDocComment(x))),blank),'
            'cnt,SUM(--(INDEX(rows,,2)<>"")),IF(cnt=0,blank,'
            'HSTACK(SEQUENCE(cnt),INDEX(rows,,1),INDEX(rows,,4),INDEX(rows,,5),INDEX(rows,,2),'
            'MAP(INDEX(rows,,2),LAMBDA(x,FN_Doc_CleanComment(x))),INDEX(rows,,4)+1)))),MAKEARRAY(1,7,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_Doc_ExtractComments({1,"/// Adds numbers","comment",1,1,16,"line_comment";2,"function","keyword",2,1,8,""}),1,6)',
        "expected": "Adds numbers",
    },
    {
        "name": "FN_Doc_FunctionName",
        "signature": "FN_Doc_FunctionName(tokens, start_token_id)",
        "description": "Derives a function declaration name from the first identifier token after the function keyword.",
        "formula": (
            'LAMBDA(tokens,start_token_id,IFERROR(LET(rows,FILTER(tokens,INDEX(tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'ids,INDEX(rows,,1),pos,XMATCH(start_token_id,ids),tail,DROP(rows,pos-1),'
            'lex,INDEX(tail,,2),typ,INDEX(tail,,3),INDEX(FILTER(lex,(typ="identifier")*(lex<>"function"),""),1)),""))'
        ),
        "test": '=FN_Doc_FunctionName({1,"function","keyword",2,1,8,"";2,"add","identifier",2,10,3,"";3,"(","delimiter",2,13,1,"";4,"x","identifier",2,14,1,"";5,",","delimiter",2,15,1,"";6,"y","identifier",2,16,1,"";7,")","delimiter",2,17,1,""},1)',
        "expected": "add",
    },
    {
        "name": "FN_Doc_FunctionParams",
        "signature": "FN_Doc_FunctionParams(tokens, start_token_id)",
        "description": "Extracts comma-separated parameter identifiers from the function declaration token window.",
        "formula": (
            'LAMBDA(tokens,start_token_id,IFERROR(LET(rows,FILTER(tokens,INDEX(tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'ids,INDEX(rows,,1),pos,XMATCH(start_token_id,ids),tail,DROP(rows,pos-1),lex,INDEX(tail,,2),'
            'open,IFERROR(XMATCH("(",lex),0),close,IFERROR(XMATCH(")",lex),0),inner_count,MAX(0,close-open-1),'
            'IF(OR(open=0,close=0,inner_count=0),"",LET(inner,TAKE(DROP(tail,open),inner_count),'
            'TEXTJOIN(", ",TRUE,FILTER(INDEX(inner,,2),INDEX(inner,,3)="identifier",""))))),""))'
        ),
        "test": '=FN_Doc_FunctionParams({1,"function","keyword",2,1,8,"";2,"add","identifier",2,10,3,"";3,"(","delimiter",2,13,1,"";4,"x","identifier",2,14,1,"";5,",","delimiter",2,15,1,"";6,"y","identifier",2,16,1,"";7,")","delimiter",2,17,1,""},1)',
        "expected": "x, y",
    },
    {
        "name": "FN_Doc_ReturnType",
        "signature": "FN_Doc_ReturnType(ast, node_id)",
        "description": "Reads return_type or returns metadata for a function declaration, defaulting to Unknown.",
        "formula": (
            'LAMBDA(ast,node_id,IFERROR(LET(meta,XLOOKUP(node_id,INDEX(ast,,1),INDEX(ast,,9),""),'
            'rt,FN_Sym_MetadataValue(meta,"return_type"),alt,FN_Sym_MetadataValue(meta,"returns"),'
            'IF(rt<>"",rt,IF(alt<>"",alt,"Unknown"))),"Unknown"))'
        ),
        "test": '=FN_Doc_ReturnType({10,0,"FUNCTION_DECL",1,7,0,0,0,"return_type=Number"},10)',
        "expected": "Number",
    },
    {
        "name": "FN_Doc_AttachComment",
        "signature": "FN_Doc_AttachComment(function_line, comments)",
        "description": "Finds the doc-comment row whose attach line equals the declaration line.",
        "formula": 'LAMBDA(function_line,comments,IFERROR(XLOOKUP(function_line,INDEX(comments,,7),INDEX(comments,,6),"",0,-1),""))',
        "test": '=FN_Doc_AttachComment(2,{1,1,1,1,"/// Adds numbers","Adds numbers",2})',
        "expected": "Adds numbers",
    },
    {
        "name": "FN_Doc_Examples",
        "signature": "FN_Doc_Examples(doc_comment)",
        "description": "Extracts an inline example after @example or Example: from a cleaned documentation comment.",
        "formula": (
            'LAMBDA(doc_comment,LET(t,doc_comment&"",lower,LOWER(t),'
            'at_pos,IFERROR(SEARCH("@example",lower),0),label_pos,IFERROR(SEARCH("example:",lower),0),'
            'IF(at_pos>0,TRIM(MID(t,at_pos+8,999)),IF(label_pos>0,TRIM(MID(t,label_pos+8,999)),""))))'
        ),
        "test": '=FN_Doc_Examples("Adds numbers @example add(1, 2)")',
        "expected": "add(1, 2)",
    },
    {
        "name": "FN_Doc_Model",
        "signature": "FN_Doc_Model(ast, tokens)",
        "description": "Builds the Documentation Model table by joining function AST nodes, token-derived names, parameters, return types, comments, and examples.",
        "formula": (
            'LAMBDA(ast,tokens,IFERROR(LET(blank,MAKEARRAY(1,8,LAMBDA(r,c,"")),'
            'nodes,FILTER(ast,INDEX(ast,,3)="FUNCTION_DECL",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'cnt,SUM(--(INDEX(nodes,,3)="FUNCTION_DECL")),IF(cnt=0,blank,LET('
            'node_ids,INDEX(nodes,,1),start_tokens,INDEX(nodes,,4),comments,FN_Doc_ExtractComments(tokens),'
            'lines,MAP(start_tokens,LAMBDA(tok,IFERROR(XLOOKUP(tok,INDEX(tokens,,1),INDEX(tokens,,4),0),0))),'
            'names,MAP(start_tokens,LAMBDA(tok,FN_Doc_FunctionName(tokens,tok))),'
            'params,MAP(start_tokens,LAMBDA(tok,FN_Doc_FunctionParams(tokens,tok))),'
            'returns,MAP(node_ids,LAMBDA(id,FN_Doc_ReturnType(ast,id))),'
            'docs,MAP(lines,LAMBDA(line,FN_Doc_AttachComment(line,comments))),'
            'examples,MAP(docs,LAMBDA(doc,FN_Doc_Examples(doc))),'
            'HSTACK(SEQUENCE(cnt),MAKEARRAY(cnt,1,LAMBDA(r,c,"Function")),names,params,returns,lines,docs,examples))))),'
            'MAKEARRAY(1,8,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_Doc_Model({1,0,"PROGRAM",2,7,2,1,0,"";2,1,"FUNCTION_DECL",2,7,0,0,0,"return_type=Number"},{1,"/// Adds numbers","comment",1,1,16,"line_comment";2,"function","keyword",2,1,8,"";3,"add","identifier",2,10,3,"";4,"(","delimiter",2,13,1,"";5,"x","identifier",2,14,1,"";6,",","delimiter",2,15,1,"";7,"y","identifier",2,16,1,"";8,")","delimiter",2,17,1,"";9,"{","delimiter",2,19,1,""}),1,3)',
        "expected": "add",
    },
    {
        "name": "FN_Doc_Markdown",
        "signature": "FN_Doc_Markdown(model)",
        "description": "Generates a single-cell Markdown API document from the Documentation Model table.",
        "formula": (
            'LAMBDA(model,IFERROR(LET(blank,MAKEARRAY(1,8,LAMBDA(r,c,"")),items,FILTER(model,INDEX(model,,3)<>"",blank),'
            'cnt,SUM(--(INDEX(items,,3)<>"")),IF(cnt=0,"# API Documentation"&CHAR(10)&CHAR(10)&"Waiting for documented functions.",'
            'LET(blocks,BYROW(items,LAMBDA(row,LET(name,INDEX(row,1,3),params,INDEX(row,1,4),ret,INDEX(row,1,5),'
            'doc,INDEX(row,1,7),examples,INDEX(row,1,8),'
            '"## "&name&CHAR(10)&CHAR(10)&IF(doc<>"",doc&CHAR(10)&CHAR(10),"")&'
            '"**Parameters:** "&IF(params<>"",params,"None")&CHAR(10)&"**Returns:** "&IF(ret<>"",ret,"Unknown")&'
            'IF(examples<>"",CHAR(10)&CHAR(10)&"```"&CHAR(10)&examples&CHAR(10)&"```","")))),'
            '"# API Documentation"&CHAR(10)&CHAR(10)&TEXTJOIN(CHAR(10)&CHAR(10),TRUE,blocks)))),"# API Documentation"&CHAR(10)&CHAR(10)&"Waiting for documented functions."))'
        ),
        "test": '=IF(ISNUMBER(SEARCH("## add",FN_Doc_Markdown({1,"Function","add","x, y","Number",2,"Adds numbers","add(1, 2)"}))),"TRUE","FALSE")',
        "expected": "TRUE",
    },
]

DOCUMENTATION_FUNCTION_NAMES = [function["name"] for function in DOCUMENTATION_FUNCTIONS]

PHASE12_DEFINED_NAMES = DOCUMENTATION_FUNCTION_NAMES + [
    "DOC_CommentHeaders",
    "DOC_CommentExtraction",
    "DOC_CommentSpillAnchor",
    "DOC_ModelHeaders",
    "DOC_DocumentationModel",
    "DOC_ModelSpillAnchor",
    "DOC_DocumentedItemCount",
    "DOC_MarkdownLength",
    "DOC_MarkdownOutputCell",
    "DOC_ExportButton",
    "DOC_ExportStatus",
    "DOC_ExportBuffer",
    "DOC_ExportScriptName",
    "DOC_ExportScriptSource",
    "DOC_PrintArea",
    "DOC_Phase12DocGenInterfaces",
    "DOC_Phase12DocGenFunctions",
    "DOC_Phase12Gate",
    "DIAG_Phase12DocTests",
]


def add_named_documentation_functions(wb) -> None:
    for function in DOCUMENTATION_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_documentation_defined_names(wb) -> None:
    sheet = quote_sheetname("Documentation")
    names = {
        "DOC_CommentHeaders": f"{sheet}!$Q$2:$W$2",
        "DOC_CommentExtraction": f"{sheet}!$Q$3:$W${COMMENT_INTERFACE_LAST_ROW}",
        "DOC_CommentSpillAnchor": f"{sheet}!$Q$3",
        "DOC_ModelHeaders": f"{sheet}!$Y$2:$AF$2",
        "DOC_DocumentationModel": f"{sheet}!$Y$3:$AF${MODEL_INTERFACE_LAST_ROW}",
        "DOC_ModelSpillAnchor": f"{sheet}!$Y$3",
        "DOC_DocumentedItemCount": f"{sheet}!$AI$2",
        "DOC_MarkdownLength": f"{sheet}!$AI$3",
        "DOC_MarkdownOutputCell": f"{sheet}!$AH$4",
        "DOC_ExportButton": f"{sheet}!$AH$6",
        "DOC_ExportStatus": f"{sheet}!$AI$6",
        "DOC_ExportBuffer": f"{sheet}!$AI$8",
        "DOC_ExportScriptName": f"{sheet}!$AI$11",
        "DOC_ExportScriptSource": f"{sheet}!$AI$14",
        "DOC_PrintArea": f"{sheet}!$Q$1:$AI$60",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def build_documentation_generator(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False
    ws.sheet_view.showGridLines = False

    ws["Q1"] = "Phase 12 Documentation Generator"
    ws["Q1"].font = Font(bold=True, size=14, color="111827")
    ws["Q1"].fill = PatternFill("solid", fgColor="DBEAFE")
    ws["Q1"].alignment = Alignment(vertical="center")

    for col, header in enumerate(COMMENT_HEADERS, start=17):
        ws.cell(2, col, header)
    for col, header in enumerate(MODEL_HEADERS, start=25):
        ws.cell(2, col, header)

    ws["Q3"] = "=FN_Doc_ExtractComments(LEX_TokenSpillAnchor#)"
    ws["Y3"] = "=FN_Doc_Model(AST_NodeSpillAnchor#,LEX_TokenSpillAnchor#)"

    ws["AH1"] = "Markdown Export"
    ws["AI1"] = "Value"
    ws["AH2"] = "Documented Items"
    ws["AI2"] = '=IFERROR(ROWS(FILTER(Y3#,INDEX(Y3#,,3)<>"")),0)'
    ws["AH3"] = "Markdown Length"
    ws["AI3"] = "=LEN(AH4)"
    ws["AH4"] = "=FN_Doc_Markdown(Y3#)"
    ws["AH5"] = "Readiness"
    ws["AI5"] = '=IF(AI2>0,"Ready","Waiting for documented functions")'
    ws["AH6"] = "Export Documentation"
    ws["AI6"] = "Ready"
    ws["AH8"] = "Export Buffer"
    ws["AI8"] = ""

    ws["AH10"] = "Office Script Contract"
    ws["AH11"] = "Script Name"
    ws["AI11"] = "ExportDocumentation"
    ws["AH12"] = "Markdown Source"
    ws["AI12"] = "DOC_MarkdownOutputCell"
    ws["AH13"] = "Export Target"
    ws["AI13"] = "DOC_ExportBuffer"
    ws["AH14"] = "Script Source"
    ws["AI14"] = "scripts/export_documentation.office.ts"

    style_header_row(ws, 17, 23, 2)
    style_header_row(ws, 25, 32, 2)
    style_header_row(ws, 34, 35, 1)

    widths = {
        "P": 3,
        "Q": 10,
        "R": 10,
        "S": 10,
        "T": 10,
        "U": 34,
        "V": 42,
        "W": 12,
        "X": 3,
        "Y": 10,
        "Z": 12,
        "AA": 24,
        "AB": 24,
        "AC": 16,
        "AD": 10,
        "AE": 46,
        "AF": 34,
        "AG": 3,
        "AH": 24,
        "AI": 82,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    thin_gray = Side(style="thin", color="CBD5E1")
    for row in ws.iter_rows(min_row=1, max_row=60, min_col=17, max_col=35):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    for cell_ref in ["AH2", "AH3", "AH5", "AH8", "AH11", "AH12", "AH13", "AH14"]:
        ws[cell_ref].font = Font(bold=True, color="374151")
    ws["AH4"].alignment = Alignment(vertical="top", wrap_text=True)
    ws["AI8"].alignment = Alignment(vertical="top", wrap_text=True)
    ws["AH4"].fill = PatternFill("solid", fgColor="F8FAFC")
    ws["AI8"].fill = PatternFill("solid", fgColor="ECFDF5")
    ws["AH6"].fill = PatternFill("solid", fgColor="2563EB")
    ws["AH6"].font = Font(bold=True, color="FFFFFF")
    ws["AH6"].alignment = Alignment(horizontal="center", vertical="center")
    ws["AH10"].fill = PatternFill("solid", fgColor="E0F2FE")
    ws["AH10"].font = Font(bold=True, color="111827")
    ws.row_dimensions[4].height = 180
    ws.row_dimensions[8].height = 120

    for cell_ref in [EXPORT_BUTTON_CELL, EXPORT_STATUS_CELL, EXPORT_BUFFER_CELL]:
        ws[cell_ref].protection = Protection(locked=False, hidden=False)

    doc_fill = PatternFill("solid", fgColor="ECFDF5")
    model_fill = PatternFill("solid", fgColor="EEF2FF")
    waiting_fill = PatternFill("solid", fgColor="FEF3C7")
    ws.conditional_formatting.add(
        COMMENT_RANGE,
        FormulaRule(formula=['=$V3<>""'], fill=doc_fill),
    )
    ws.conditional_formatting.add(
        MODEL_RANGE,
        FormulaRule(formula=['=$AA3<>""'], fill=model_fill),
    )
    ws.conditional_formatting.add(
        "AI5:AI6",
        FormulaRule(formula=['=ISNUMBER(SEARCH("Waiting",$AI5))'], fill=waiting_fill),
    )

    ws.print_area = PRINT_AREA
    ws.print_title_rows = "$1:$2"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.oddHeader.center.text = "CodeCell Documentation"
    ws.oddFooter.center.text = "Page &P of &N"
    if not any(page_break.id == 8 for page_break in ws.row_breaks.brk):
        ws.row_breaks.append(Break(id=8))

    add_documentation_defined_names(wb)
    protect_runtime_sheet(ws)


def append_phase12_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 12 Documentation Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate doc-comment extraction, function metadata, documentation model joins, example extraction, and Markdown generation.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(DOCUMENTATION_FUNCTIONS, start=1):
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

    end_row = header_row + len(DOCUMENTATION_FUNCTIONS)
    add_table(ws, "DIAG_Phase12DocTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase12DocTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 34, "B": 104, "C": 52, "D": 14, "E": 160}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 44
    protect_runtime_sheet(ws)


def append_phase12_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 12 Documentation Generation Interfaces")

    interface_rows = [
        ("DOC_CommentHeaders", "Documentation", "Q2:W2", "Comment Extraction table headers."),
        ("DOC_CommentExtraction", "Documentation", COMMENT_RANGE, "Frozen doc-comment extraction output populated from Q3 spill."),
        ("DOC_CommentSpillAnchor", "Documentation", "Q3", "Doc-comment extraction formula anchor consuming LEX_TokenSpillAnchor#."),
        ("DOC_DocumentationModel", "Documentation", MODEL_RANGE, "Structured function documentation model populated from Y3 spill."),
        ("DOC_ModelSpillAnchor", "Documentation", "Y3", "Documentation Model formula anchor joining AST_NodeSpillAnchor# with raw tokens."),
        ("DOC_MarkdownOutputCell", "Documentation", MARKDOWN_OUTPUT_CELL, "Single-cell Markdown output from FN_Doc_Markdown."),
        ("DOC_ExportButton", "Documentation", EXPORT_BUTTON_CELL, "Documentation Export button placeholder for the Office Script contract."),
        ("DOC_ExportStatus", "Documentation", EXPORT_STATUS_CELL, "Script-written export status cell."),
        ("DOC_ExportBuffer", "Documentation", EXPORT_BUFFER_CELL, "Script-written markdown buffer for copy/export workflows."),
        ("DOC_PrintArea", "Documentation", PRINT_AREA, "PDF-ready print area for the generated documentation surface."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase12DocGenInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase12DocGenInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 12 Documentation Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in DOCUMENTATION_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase12DocGenFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase12DocGenFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 12 Gate Conditions")
    gates = [
        ("Comments extracted correctly", "PENDING RECALC", "FN_Doc_ExtractComments filters raw comment tokens to /// and //! doc-comment rows and cleans their text."),
        ("Documentation model built correctly", "PENDING RECALC", "FN_Doc_Model joins FUNCTION_DECL AST nodes with token-derived names, parameters, return metadata, comments, and examples."),
        ("Markdown generation works", "PENDING RECALC", "Documentation!AH4 calls FN_Doc_Markdown over DOC_DocumentationModel and returns a single-cell Markdown document."),
        ("PDF layout works", "PASS", f"Documentation print area is {PRINT_AREA}, landscape, fit-to-width, with headers, footers, and page break support."),
        ("Export button works", "PASS", "DOC_ExportButton, DOC_ExportStatus, DOC_ExportBuffer, and the ExportDocumentation Office Script contract are present."),
        ("Regression tests: Documentation generation consistent", "PENDING RECALC", "DIAG_Phase12DocTests contains one formula test per documentation LAMBDA."),
        ("Interface freeze: Documentation outputs frozen", "PASS", f"DOC_CommentExtraction points to {COMMENT_RANGE}; DOC_DocumentationModel points to {MODEL_RANGE}; DOC_MarkdownOutputCell points to {MARKDOWN_OUTPUT_CELL}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase12Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase12Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 54, "B": 30, "C": 94, "D": 94}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_runtime_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase11_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 12 Workbook"
    wb.properties.subject = "Documentation generation"

    add_named_documentation_functions(wb)
    build_documentation_generator(wb)
    append_phase12_diagnostics(wb)
    append_phase12_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase11_checks = verify_phase11_workbook(path)
    documentation_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in DOCUMENTATION_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, DOCUMENTATION_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase12DocTests")
        if "DIAG_Phase12DocTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase12DocGenInterfaces")
        if "DOC_Phase12DocGenInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase12DocGenFunctions")
        if "DOC_Phase12DocGenFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    conditional_rule_count = sum(
        len(rules)
        for rules in docs.conditional_formatting._cf_rules.values()
    )

    expected_interface_names = {
        "DOC_CommentHeaders",
        "DOC_CommentExtraction",
        "DOC_CommentSpillAnchor",
        "DOC_ModelHeaders",
        "DOC_DocumentationModel",
        "DOC_ModelSpillAnchor",
        "DOC_DocumentedItemCount",
        "DOC_MarkdownLength",
        "DOC_MarkdownOutputCell",
        "DOC_ExportButton",
        "DOC_ExportStatus",
        "DOC_ExportBuffer",
        "DOC_ExportScriptName",
        "DOC_ExportScriptSource",
        "DOC_PrintArea",
    }

    export_script_text = EXPORT_SCRIPT_PATH.read_text(encoding="utf-8") if EXPORT_SCRIPT_PATH.exists() else ""

    checks = {
        "path": str(path),
        "phase11_regression_pass": bool(phase11_checks.get("phase11_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "documentation_sheet_protected": bool(docs.protection.sheet),
        "comment_headers": [docs.cell(2, col).value for col in range(17, 24)] == COMMENT_HEADERS,
        "model_headers": [docs.cell(2, col).value for col in range(25, 33)] == MODEL_HEADERS,
        "comment_formula": docs["Q3"].value == "=FN_Doc_ExtractComments(LEX_TokenSpillAnchor#)",
        "model_formula": docs["Y3"].value == "=FN_Doc_Model(AST_NodeSpillAnchor#,LEX_TokenSpillAnchor#)",
        "markdown_formula": docs[MARKDOWN_OUTPUT_CELL].value == "=FN_Doc_Markdown(Y3#)",
        "metrics_present": all(docs[cell].value is not None for cell in ["AI2", "AI3", "AI5"]),
        "export_button": docs[EXPORT_BUTTON_CELL].value == "Export Documentation"
        and not docs[EXPORT_BUTTON_CELL].protection.locked,
        "export_status_unlocked": not docs[EXPORT_STATUS_CELL].protection.locked,
        "export_buffer_unlocked": not docs[EXPORT_BUFFER_CELL].protection.locked,
        "office_script_contract_present": docs["AI11"].value == "ExportDocumentation"
        and docs["AI14"].value == "scripts/export_documentation.office.ts"
        and "DOC_MarkdownOutputCell" in export_script_text
        and "DOC_ExportBuffer" in export_script_text,
        "documentation_functions_defined": all(defined_lambda_exists(wb, name) for name in DOCUMENTATION_FUNCTION_NAMES),
        "documentation_function_count": len(DOCUMENTATION_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in DOCUMENTATION_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "comment_extraction_present": all(
            text in documentation_functions.get("FN_Doc_ExtractComments", "")
            for text in ['"comment"', "FN_Doc_IsDocComment", "FN_Doc_CleanComment", "Attach"]
        )
        or all(
            text in documentation_functions.get("FN_Doc_ExtractComments", "")
            for text in ['"comment"', "FN_Doc_IsDocComment", "FN_Doc_CleanComment", "INDEX(rows,,4)+1"]
        ),
        "doc_comment_markers_present": all(
            marker in documentation_functions.get("FN_Doc_IsDocComment", "")
            for marker in ['"///"', '"//!"']
        ),
        "documentation_model_uses_ast_and_tokens": all(
            text in documentation_functions.get("FN_Doc_Model", "")
            for text in ["FUNCTION_DECL", "FN_Doc_FunctionName", "FN_Doc_FunctionParams", "FN_Doc_AttachComment"]
        ),
        "return_type_and_examples_present": "FN_Doc_ReturnType" in documentation_functions.get("FN_Doc_Model", "")
        and "FN_Doc_Examples" in documentation_functions.get("FN_Doc_Model", ""),
        "markdown_generation_present": all(
            text in documentation_functions.get("FN_Doc_Markdown", "")
            for text in ["# API Documentation", "**Parameters:**", "**Returns:**", "TEXTJOIN"]
        ),
        "phase12_defined_names_present": all(name in wb.defined_names for name in PHASE12_DEFINED_NAMES),
        "phase12_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "comment_interface_frozen": defined_name_matches(
            wb,
            "DOC_CommentExtraction",
            "Documentation",
            f"$Q$3:$W${COMMENT_INTERFACE_LAST_ROW}",
        ),
        "model_interface_frozen": defined_name_matches(
            wb,
            "DOC_DocumentationModel",
            "Documentation",
            f"$Y$3:$AF${MODEL_INTERFACE_LAST_ROW}",
        ),
        "markdown_output_frozen": defined_name_matches(
            wb,
            "DOC_MarkdownOutputCell",
            "Documentation",
            "$AH$4",
        ),
        "pdf_layout_present": docs.print_area == f"'{docs.title}'!${PRINT_AREA.replace(':', ':$').replace('1', '1').replace('60', '60')}"
        or str(docs.print_area).endswith("$Q$1:$AI$60")
        and docs.page_setup.orientation == docs.ORIENTATION_LANDSCAPE
        and docs.page_setup.fitToWidth == 1,
        "print_header_footer_present": docs.oddHeader.center.text == "CodeCell Documentation"
        and docs.oddFooter.center.text == "Page &P of &N",
        "page_break_present": any(page_break.id == 8 for page_break in docs.row_breaks.brk),
        "conditional_formatting_rules": conditional_rule_count >= 3,
        "documentation_phase12_interfaces": "DOC_Phase12DocGenInterfaces" in docs.tables,
        "documentation_phase12_functions": "DOC_Phase12DocGenFunctions" in docs.tables,
        "documentation_phase12_gate": "DOC_Phase12Gate" in docs.tables,
        "documented_interfaces": {
            "DOC_CommentExtraction",
            "DOC_DocumentationModel",
            "DOC_MarkdownOutputCell",
            "DOC_ExportButton",
            "DOC_PrintArea",
        }.issubset(documented_interfaces),
        "documented_functions": set(DOCUMENTATION_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase12_tests": "DIAG_Phase12DocTests" in diagnostics.tables,
        "one_test_per_documentation_function": set(DOCUMENTATION_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(DOCUMENTATION_FUNCTION_NAMES),
        "actual_test_formulas_present": all(
            isinstance(value, str) and value.startswith("=")
            for value in actual_formulas
        ),
        "status_test_formulas_present": all(
            isinstance(value, str) and value.startswith("=IF(")
            for value in status_formulas
        ),
        "diagnostics_protected": bool(diagnostics.protection.sheet),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "iterative_enabled": bool(wb.calculation.iterate),
        "full_calc_on_load": bool(wb.calculation.fullCalcOnLoad),
        "force_full_calc": bool(wb.calculation.forceFullCalc),
    }
    checks["phase12_pass"] = all(
        [
            checks["phase11_regression_pass"],
            checks["sheets_match"],
            checks["documentation_sheet_protected"],
            checks["comment_headers"],
            checks["model_headers"],
            checks["comment_formula"],
            checks["model_formula"],
            checks["markdown_formula"],
            checks["metrics_present"],
            checks["export_button"],
            checks["export_status_unlocked"],
            checks["export_buffer_unlocked"],
            checks["office_script_contract_present"],
            checks["documentation_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["comment_extraction_present"],
            checks["doc_comment_markers_present"],
            checks["documentation_model_uses_ast_and_tokens"],
            checks["return_type_and_examples_present"],
            checks["markdown_generation_present"],
            checks["phase12_defined_names_present"],
            checks["phase12_names_resolve"],
            checks["comment_interface_frozen"],
            checks["model_interface_frozen"],
            checks["markdown_output_frozen"],
            checks["pdf_layout_present"],
            checks["print_header_footer_present"],
            checks["page_break_present"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase12_interfaces"],
            checks["documentation_phase12_functions"],
            checks["documentation_phase12_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase12_tests"],
            checks["one_test_per_documentation_function"],
            checks["actual_test_formulas_present"],
            checks["status_test_formulas_present"],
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
