from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import quote_sheetname

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style, protect_pipeline_sheet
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
    reset_pipeline_sheet,
    style_header_row,
    table_values,
)
from build_phase9 import (
    build_workbook as build_phase9_workbook,
    verify_workbook as verify_phase9_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase10.xlsx"
)

IR_HEADERS = [
    "IR_ID",
    "Opcode",
    "Operand1",
    "Operand2",
    "Operand3",
    "Line_Ref",
    "Node_Ref",
]

SYMBOL_MAP_HEADERS = [
    "Original_Name",
    "Compressed_Name",
]

IR_INTERFACE_LAST_ROW = 5000
SYMBOL_MAP_INTERFACE_LAST_ROW = 1000

IR_RANGE = f"A2:G{IR_INTERFACE_LAST_ROW}"
SYMBOL_MAP_RANGE = f"I2:J{SYMBOL_MAP_INTERFACE_LAST_ROW}"


GENERATION_FUNCTIONS = [
    {
        "name": "FN_IR_Opcode",
        "signature": "FN_IR_Opcode(node_type, operator)",
        "description": "Maps optimized AST node types and binary operators to stable numeric IR opcodes.",
        "formula": (
            'LAMBDA(node_type,operator,LET(t,node_type&"",op,operator&"",'
            'IF(t="PROGRAM",0,IF(t="FUNCTION_DECL",4,IF(t="BLOCK_STMT",5,IF(t="EXPR_STMT",6,'
            'IF(t="LITERAL",1,IF(t="IDENTIFIER",2,IF(t="ASSIGN_STMT",16,'
            'IF(t="BINARY_EXPR",IF(op="+",32,IF(op="-",33,IF(op="*",34,IF(op="/",35,'
            'IF(op="==",36,IF(op="!=",37,IF(op="<",38,IF(op=">",39,IF(op="<=",40,'
            'IF(op=">=",41,IF(op="&&",42,IF(op="||",43,31)))))))))))),'
            'IF(t="CALL_EXPR",48,IF(t="RETURN_STMT",64,IF(t="IF_STMT",80,'
            'IF(t="WHILE_STMT",96,IF(t="ELSE_STMT",81,255)))))))))))))'
        ),
        "test": '=TEXT(FN_IR_Opcode("BINARY_EXPR","+"),"0")',
        "expected": "32",
    },
    {
        "name": "FN_IR_Operand1",
        "signature": "FN_IR_Operand1(node_type, metadata)",
        "description": "Derives the primary IR operand from AST metadata.",
        "formula": (
            'LAMBDA(node_type,metadata,LET(t,node_type&"",m,metadata&"",'
            'lex,FN_Sym_MetadataValue(m,"lexeme"),op,FN_Sym_MetadataValue(m,"operator"),'
            'target,FN_Sym_MetadataValue(m,"target"),callee,FN_Sym_MetadataValue(m,"callee"),'
            'name,FN_Sym_MetadataValue(m,"name"),cond,FN_Sym_MetadataValue(m,"condition"),'
            'ret,FN_Sym_MetadataValue(m,"return"),'
            'IF(t="LITERAL",lex,IF(t="IDENTIFIER",lex,IF(t="BINARY_EXPR",op,'
            'IF(t="ASSIGN_STMT",IF(target<>"",target,lex),IF(t="CALL_EXPR",IF(callee<>"",callee,lex),'
            'IF(t="FUNCTION_DECL",IF(name<>"",name,lex),IF(OR(t="IF_STMT",t="WHILE_STMT"),cond,'
            'IF(t="RETURN_STMT",ret,"")))))))))'
        ),
        "test": '=FN_IR_Operand1("ASSIGN_STMT","target=x;value=5")',
        "expected": "x",
    },
    {
        "name": "FN_IR_Operand2",
        "signature": "FN_IR_Operand2(node_type, metadata)",
        "description": "Derives the secondary IR operand from AST metadata.",
        "formula": (
            'LAMBDA(node_type,metadata,LET(t,node_type&"",m,metadata&"",'
            'left,FN_Sym_MetadataValue(m,"left"),value,FN_Sym_MetadataValue(m,"value"),'
            'args,FN_Sym_MetadataValue(m,"args"),params,FN_Sym_MetadataValue(m,"params"),'
            'IF(t="BINARY_EXPR",left,IF(t="ASSIGN_STMT",value,IF(t="CALL_EXPR",args,'
            'IF(t="FUNCTION_DECL",params,"")))))'
        ),
        "test": '=FN_IR_Operand2("BINARY_EXPR","operator=+;left=1;right=2")',
        "expected": "1",
    },
    {
        "name": "FN_IR_Operand3",
        "signature": "FN_IR_Operand3(node_type, metadata)",
        "description": "Derives the tertiary IR operand and preserves code-generation flags.",
        "formula": (
            'LAMBDA(node_type,metadata,LET(t,node_type&"",m,metadata&"",'
            'right,FN_Sym_MetadataValue(m,"right"),tail,FN_Sym_MetadataValue(m,"TailCall"),'
            'folded,FN_Sym_MetadataValue(m,"folded"),lowered,FN_Sym_MetadataValue(m,"lowered"),'
            'IF(t="BINARY_EXPR",right,TEXTJOIN(";",TRUE,IF(tail<>"","TailCall="&tail,""),'
            'IF(folded<>"","folded="&folded,""),IF(lowered<>"","lowered="&lowered,"")))))'
        ),
        "test": '=FN_IR_Operand3("CALL_EXPR","callee=f;TailCall=TRUE")',
        "expected": "TailCall=TRUE",
    },
    {
        "name": "FN_IR_Generate",
        "signature": "FN_IR_Generate(ast)",
        "description": "Traverses the optimized AST as a flat adjacency list and emits a linear IR instruction table.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(blank,MAKEARRAY(1,7,LAMBDA(r,c,"")),'
            'nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'cnt,SUM(--(INDEX(nodes,,3)<>"")),IF(cnt=0,blank,LET('
            'ids,INDEX(nodes,,1),types,INDEX(nodes,,3),starts,INDEX(nodes,,4),metas,INDEX(nodes,,9),'
            'opcodes,MAP(types,metas,LAMBDA(t,m,FN_IR_Opcode(t,FN_Sym_MetadataValue(m,"operator")))),'
            'operand1,MAP(types,metas,LAMBDA(t,m,FN_IR_Operand1(t,m))),'
            'operand2,MAP(types,metas,LAMBDA(t,m,FN_IR_Operand2(t,m))),'
            'operand3,MAP(types,metas,LAMBDA(t,m,FN_IR_Operand3(t,m))),'
            'lines,MAP(starts,LAMBDA(tok,IFERROR(XLOOKUP(tok,INDEX(LEX_FilteredTokenStream,,1),'
            'INDEX(LEX_FilteredTokenStream,,4),0),0))),'
            'HSTACK(SEQUENCE(cnt),opcodes,operand1,operand2,operand3,lines,ids))))),blank))'
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_IR_Generate({1,0,"LITERAL",0,1,0,0,0,"lexeme=7"}),1,0))',
        "expected": "1|1|7|||0|1",
    },
    {
        "name": "FN_Gen_SymbolMap",
        "signature": "FN_Gen_SymbolMap(symbols)",
        "description": "Builds a deterministic two-column symbol compression map from the Symbol Schema output.",
        "formula": (
            'LAMBDA(symbols,IFERROR(LET(blank,MAKEARRAY(1,2,LAMBDA(r,c,"")),'
            'valid,FILTER(symbols,INDEX(symbols,,2)<>"",MAKEARRAY(1,6,LAMBDA(r,c,""))),'
            'names,SORT(UNIQUE(INDEX(valid,,2))),cnt,SUM(--(names<>"")),'
            'IF(cnt=0,blank,HSTACK(names,"a"&SEQUENCE(cnt))))),MAKEARRAY(1,2,LAMBDA(r,c,""))))'
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Gen_SymbolMap({1,"total",0,"Number",1,"";2,"total",0,"Number",3,""}),1,0))',
        "expected": "total|a1",
    },
    {
        "name": "FN_Gen_CompressName",
        "signature": "FN_Gen_CompressName(name, symbol_map)",
        "description": "Returns a compressed symbol name when a mapping exists, otherwise preserves the original name.",
        "formula": (
            'LAMBDA(name,symbol_map,IFERROR(LET(n,name&"",valid,FILTER(symbol_map,INDEX(symbol_map,,1)<>"",'
            'MAKEARRAY(1,2,LAMBDA(r,c,""))),XLOOKUP(n,INDEX(valid,,1),INDEX(valid,,2),n)),name&""))'
        ),
        "test": '=FN_Gen_CompressName("total",{"total","a1"})',
        "expected": "a1",
    },
    {
        "name": "FN_Gen_NodeLexeme",
        "signature": "FN_Gen_NodeLexeme(node_type, metadata, symbol_map)",
        "description": "Emits a compact source fragment for one AST node using metadata and the symbol compression map.",
        "formula": (
            'LAMBDA(node_type,metadata,symbol_map,LET(t,node_type&"",m,metadata&"",'
            'lex,FN_Sym_MetadataValue(m,"lexeme"),target,FN_Sym_MetadataValue(m,"target"),'
            'value,FN_Sym_MetadataValue(m,"value"),op,FN_Sym_MetadataValue(m,"operator"),'
            'left,FN_Sym_MetadataValue(m,"left"),right,FN_Sym_MetadataValue(m,"right"),'
            'callee,FN_Sym_MetadataValue(m,"callee"),args,FN_Sym_MetadataValue(m,"args"),'
            'ret,FN_Sym_MetadataValue(m,"return"),'
            'IF(t="ASSIGN_STMT",FN_Gen_CompressName(target,symbol_map)&"="&value&";",'
            'IF(t="IDENTIFIER",FN_Gen_CompressName(lex,symbol_map),IF(t="LITERAL",lex,'
            'IF(t="BINARY_EXPR",left&op&right,IF(t="CALL_EXPR",callee&"("&args&");",'
            'IF(t="RETURN_STMT","return "&ret&";","")))))))'
        ),
        "test": '=FN_Gen_NodeLexeme("ASSIGN_STMT","target=x;value=5",{"x","a1"})',
        "expected": "a1=5;",
    },
    {
        "name": "FN_Gen_Minified",
        "signature": "FN_Gen_Minified(ast, symbol_map)",
        "description": "Emits minified source by joining compact AST fragments and suppressing empty/comment-only nodes.",
        "formula": (
            'LAMBDA(ast,symbol_map,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",'
            'MAKEARRAY(1,9,LAMBDA(r,c,""))),fragments,MAP(INDEX(nodes,,3),INDEX(nodes,,9),'
            'LAMBDA(t,m,FN_Gen_NodeLexeme(t,m,symbol_map))),TEXTJOIN("",TRUE,FILTER(fragments,fragments<>"",""))),""))'
        ),
        "test": '=FN_Gen_Minified({1,0,"ASSIGN_STMT",1,3,0,0,0,"target=x;value=5"},{"x","a1"})',
        "expected": "a1=5;",
    },
    {
        "name": "FN_Gen_FormatLine",
        "signature": "FN_Gen_FormatLine(node_type, metadata, scope_id)",
        "description": "Formats one AST node as readable source with indentation derived from Scope_ID.",
        "formula": (
            'LAMBDA(node_type,metadata,scope_id,LET(t,node_type&"",m,metadata&"",indent,REPT("    ",MAX(0,scope_id)),'
            'lex,FN_Sym_MetadataValue(m,"lexeme"),target,FN_Sym_MetadataValue(m,"target"),'
            'value,FN_Sym_MetadataValue(m,"value"),op,FN_Sym_MetadataValue(m,"operator"),'
            'left,FN_Sym_MetadataValue(m,"left"),right,FN_Sym_MetadataValue(m,"right"),'
            'callee,FN_Sym_MetadataValue(m,"callee"),args,FN_Sym_MetadataValue(m,"args"),'
            'ret,FN_Sym_MetadataValue(m,"return"),name,FN_Sym_MetadataValue(m,"name"),params,FN_Sym_MetadataValue(m,"params"),'
            'IF(t="ASSIGN_STMT",indent&target&" = "&value&";",IF(t="BINARY_EXPR",indent&left&" "&op&" "&right,'
            'IF(t="CALL_EXPR",indent&callee&"("&args&");",IF(t="RETURN_STMT",indent&"return "&ret&";",'
            'IF(t="FUNCTION_DECL",indent&"function "&name&"("&params&") {",IF(t="BLOCK_STMT",indent&"}",'
            'IF(t="COMMENT",indent&lex,"")))))))'
        ),
        "test": '=FN_Gen_FormatLine("ASSIGN_STMT","target=x;value=5",1)',
        "expected": "    x = 5;",
    },
    {
        "name": "FN_Gen_Pretty",
        "signature": "FN_Gen_Pretty(ast)",
        "description": "Emits readable source text from AST nodes while preserving comment nodes.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'lines,MAP(INDEX(nodes,,3),INDEX(nodes,,9),INDEX(nodes,,8),LAMBDA(t,m,s,FN_Gen_FormatLine(t,m,s))),'
            'TEXTJOIN(CHAR(10),TRUE,FILTER(lines,lines<>"",""))),""))'
        ),
        "test": '=FN_Gen_Pretty({1,0,"ASSIGN_STMT",1,3,0,0,0,"target=x;value=5"})',
        "expected": "x = 5;",
    },
    {
        "name": "FN_Gen_Bytecode",
        "signature": "FN_Gen_Bytecode(ir)",
        "description": "Serializes the generated IR into a linear bytecode instruction stream.",
        "formula": (
            'LAMBDA(ir,IFERROR(LET(valid,FILTER(ir,INDEX(ir,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'FN_Ser_EncodeBytecode(CHOOSECOLS(valid,2,3,4,5))),""))'
        ),
        "test": '=FN_Gen_Bytecode({1,1,"7","","",0,1;2,32,"1","2","",0,2})',
        "expected": "1:7 20:1,2",
    },
    {
        "name": "FN_Gen_JSON",
        "signature": "FN_Gen_JSON(ast)",
        "description": "Builds a non-recursive JSON array representation of the optimized AST.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'rows,BYROW(nodes,LAMBDA(r,"{""id"":"&INDEX(r,1,1)&",""parent"":"&INDEX(r,1,2)&'
            '",""type"":"""&FN_Ser_EscapeString(INDEX(r,1,3)&"")&""",""scope"":"&INDEX(r,1,8)&'
            '",""metadata"":"""&FN_Ser_EscapeString(INDEX(r,1,9)&"")&"""}")),'
            '"["&TEXTJOIN(",",TRUE,rows)&"]"),"[]"))'
        ),
        "test": '=FN_Gen_JSON({1,0,"LITERAL",1,1,0,0,0,"lexeme=7"})',
        "expected": '[{"id":1,"parent":0,"type":"LITERAL","scope":0,"metadata":"lexeme=7"}]',
    },
    {
        "name": "FN_Gen_SelectTarget",
        "signature": "FN_Gen_SelectTarget(target, minified, pretty, bytecode, json_output)",
        "description": "Selects the clipboard-ready output text for the active target format.",
        "formula": (
            'LAMBDA(target,minified,pretty,bytecode,json_output,LET(t,target&"",'
            'IF(t="Minified",minified,IF(t="Pretty",pretty,IF(t="Bytecode",bytecode,'
            'IF(t="JSON",json_output,minified))))))'
        ),
        "test": '=FN_Gen_SelectTarget("JSON","m","p","b","j")',
        "expected": "j",
    },
]

GENERATION_FUNCTION_NAMES = [function["name"] for function in GENERATION_FUNCTIONS]

PHASE10_DEFINED_NAMES = GENERATION_FUNCTION_NAMES + [
    "GEN_IRHeaders",
    "GEN_IRTable",
    "GEN_IRSpillAnchor",
    "GEN_SymbolMapHeaders",
    "GEN_SymbolMap",
    "GEN_SymbolMapSpillAnchor",
    "GEN_SelectedTarget",
    "GEN_TargetSelector",
    "GEN_MinifiedOutput",
    "GEN_PrettyOutput",
    "GEN_BytecodeOutput",
    "GEN_JSONOutput",
    "GEN_FinalOutputCell",
    "GEN_ClipboardReadyCell",
    "GEN_IRInstructionCount",
    "GEN_SymbolCompressionCount",
    "GEN_FinalOutputLength",
    "DOC_Phase10GenerationInterfaces",
    "DOC_Phase10GenerationFunctions",
    "DOC_Phase10Gate",
    "DIAG_Phase10GenerationTests",
]


def add_named_generation_functions(wb) -> None:
    for function in GENERATION_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_generation_defined_names(wb) -> None:
    output_sheet = quote_sheetname("Output_Binary")
    names = {
        "GEN_IRHeaders": f"{output_sheet}!$A$1:$G$1",
        "GEN_IRTable": f"{output_sheet}!$A$2:$G${IR_INTERFACE_LAST_ROW}",
        "GEN_IRSpillAnchor": f"{output_sheet}!$A$2",
        "GEN_SymbolMapHeaders": f"{output_sheet}!$I$1:$J$1",
        "GEN_SymbolMap": f"{output_sheet}!$I$2:$J${SYMBOL_MAP_INTERFACE_LAST_ROW}",
        "GEN_SymbolMapSpillAnchor": f"{output_sheet}!$I$2",
        "GEN_SelectedTarget": f"{output_sheet}!$L$2",
        "GEN_TargetSelector": f"{quote_sheetname('Editor_UI')}!$G$2",
        "GEN_MinifiedOutput": f"{output_sheet}!$L$4",
        "GEN_PrettyOutput": f"{output_sheet}!$L$5",
        "GEN_BytecodeOutput": f"{output_sheet}!$L$6",
        "GEN_JSONOutput": f"{output_sheet}!$L$7",
        "GEN_FinalOutputCell": f"{output_sheet}!$L$9",
        "GEN_ClipboardReadyCell": f"{output_sheet}!$L$9",
        "GEN_IRInstructionCount": f"{output_sheet}!$Q$2",
        "GEN_SymbolCompressionCount": f"{output_sheet}!$Q$3",
        "GEN_FinalOutputLength": f"{output_sheet}!$Q$4",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def build_output_binary(wb) -> None:
    ws = wb["Output_Binary"]
    reset_pipeline_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(IR_HEADERS, start=1):
        ws.cell(1, col, header)
    for col, header in enumerate(SYMBOL_MAP_HEADERS, start=9):
        ws.cell(1, col, header)

    ws["A2"] = "=FN_IR_Generate(OPT_NodeSpillAnchor#)"
    ws["I2"] = "=FN_Gen_SymbolMap(SYM_SymbolSpillAnchor#)"

    ws["K1"] = "Output"
    ws["L1"] = "Value"
    ws["K2"] = "Selected Target"
    ws["L2"] = "=UI_TargetOutputFormat"
    ws["K4"] = "Minified"
    ws["L4"] = "=FN_Gen_Minified(OPT_NodeSpillAnchor#,I2#)"
    ws["K5"] = "Pretty"
    ws["L5"] = "=FN_Gen_Pretty(OPT_NodeSpillAnchor#)"
    ws["K6"] = "Bytecode"
    ws["L6"] = "=FN_Gen_Bytecode(A2#)"
    ws["K7"] = "JSON"
    ws["L7"] = "=FN_Gen_JSON(OPT_NodeSpillAnchor#)"
    ws["K9"] = "Clipboard Ready"
    ws["L9"] = "=FN_Gen_SelectTarget(L2,L4,L5,L6,L7)"

    ws["P1"] = "Metric"
    ws["Q1"] = "Value"
    ws["P2"] = "IR Instruction Count"
    ws["Q2"] = '=IFERROR(ROWS(FILTER(A2#,INDEX(A2#,,2)<>"")),0)'
    ws["P3"] = "Compressed Symbol Count"
    ws["Q3"] = '=IFERROR(ROWS(FILTER(I2#,INDEX(I2#,,1)<>"")),0)'
    ws["P4"] = "Final Output Length"
    ws["Q4"] = "=IFERROR(LEN(L9),0)"
    ws["P5"] = "Active Target"
    ws["Q5"] = '=IFERROR(L2,"")'

    style_header_row(ws, 1, 7)
    style_header_row(ws, 9, 12)
    style_header_row(ws, 16, 17)

    widths = {
        "A": 12,
        "B": 10,
        "C": 24,
        "D": 24,
        "E": 24,
        "F": 12,
        "G": 12,
        "H": 4,
        "I": 24,
        "J": 20,
        "K": 22,
        "L": 86,
        "P": 28,
        "Q": 18,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row in range(1, 10):
        for col in range(1, 18):
            ws.cell(row, col).alignment = Alignment(vertical="top", wrap_text=True)
    for cell_ref in ["L4", "L5", "L6", "L7", "L9"]:
        ws[cell_ref].alignment = Alignment(vertical="top", wrap_text=True)
    ws["L9"].fill = PatternFill("solid", fgColor="ECFDF5")
    ws["L9"].font = Font(color="064E3B")
    ws.row_dimensions[9].height = 80

    bytecode_fill = PatternFill("solid", fgColor="E0F2FE")
    terminal_fill = PatternFill("solid", fgColor="F8FAFC")
    selected_fill = PatternFill("solid", fgColor="DCFCE7")
    ws.conditional_formatting.add(
        IR_RANGE,
        FormulaRule(formula=["=$B2>=32"], fill=bytecode_fill),
    )
    ws.conditional_formatting.add(
        IR_RANGE,
        FormulaRule(formula=["=$B2=255"], fill=terminal_fill),
    )
    ws.conditional_formatting.add(
        "K4:L7",
        FormulaRule(formula=["=$K4=$L$2"], fill=selected_fill),
    )

    add_generation_defined_names(wb)
    protect_pipeline_sheet(ws)


def append_phase10_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 10 IR and Generation Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate IR opcodes, operand extraction, symbol compression, target emitters, JSON serialization, bytecode, and target selection.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(GENERATION_FUNCTIONS, start=1):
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

    end_row = header_row + len(GENERATION_FUNCTIONS)
    add_table(ws, "DIAG_Phase10GenerationTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase10GenerationTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 34, "B": 86, "C": 62, "D": 14, "E": 140}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 42
    protect_pipeline_sheet(ws)


def append_phase10_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 10 IR and Generation Interfaces")

    interface_rows = [
        ("GEN_IRHeaders", "Output_Binary", "A1:G1", "IR headers matching the frozen Intermediate Representation Schema."),
        ("GEN_IRTable", "Output_Binary", IR_RANGE, "Frozen IR output populated from A2 spill."),
        ("GEN_IRSpillAnchor", "Output_Binary", "A2", "IR generator formula anchor consuming OPT_NodeSpillAnchor#."),
        ("GEN_SymbolMap", "Output_Binary", SYMBOL_MAP_RANGE, "Two-column original name to compressed name export map."),
        ("GEN_SymbolMapSpillAnchor", "Output_Binary", "I2", "Symbol compression map formula anchor."),
        ("GEN_TargetSelector", "Editor_UI", "G2", "User-selected export target validation cell."),
        ("GEN_MinifiedOutput", "Output_Binary", "L4", "Minified source target output."),
        ("GEN_PrettyOutput", "Output_Binary", "L5", "Pretty source target output."),
        ("GEN_BytecodeOutput", "Output_Binary", "L6", "Bytecode target output."),
        ("GEN_JSONOutput", "Output_Binary", "L7", "JSON AST target output."),
        ("GEN_FinalOutputCell", "Output_Binary", "L9", "Clipboard-ready selected output in a single cell."),
        ("GEN_IRInstructionCount", "Output_Binary", "Q2", "Formula-driven IR instruction count metric."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase10GenerationInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase10GenerationInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 10 IR and Generation Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in GENERATION_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase10GenerationFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase10GenerationFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 10 Gate Conditions")
    gates = [
        ("IR generated correctly for all AST nodes", "PENDING RECALC", "Output_Binary!A2 spills FN_IR_Generate over OPT_NodeSpillAnchor# using stable opcode and operand LAMBDAs."),
        ("All four output targets work correctly", "PENDING RECALC", "Minified, Pretty, Bytecode, and JSON outputs are exposed in Output_Binary!L4:L7 with one formula test per emitter."),
        ("Symbol compression works", "PENDING RECALC", "Output_Binary!I2 spills FN_Gen_SymbolMap from SYM_SymbolSpillAnchor# and minified generation uses FN_Gen_CompressName."),
        ("Clipboard-ready output available", "PASS", "Output_Binary!L9 selects the active target and provides the final single-cell output."),
        ("Regression tests: All targets produce correct output for test programs", "PENDING RECALC", "DIAG_Phase10GenerationTests contains one formula test per IR/generation LAMBDA."),
        ("Interface freeze: IR and Generation outputs frozen", "PASS", f"GEN_IRTable points to {IR_RANGE}; GEN_SymbolMap points to {SYMBOL_MAP_RANGE}; GEN_FinalOutputCell points to L9."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase10Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase10Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 52, "B": 30, "C": 90, "D": 92}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase9_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 10 Workbook"
    wb.properties.subject = "Intermediate representation and code generation"

    add_named_generation_functions(wb)
    build_output_binary(wb)
    append_phase10_diagnostics(wb)
    append_phase10_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    output = wb["Output_Binary"]
    editor = wb["Editor_UI"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase9_checks = verify_phase9_workbook(path)
    generation_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in GENERATION_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, GENERATION_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase10GenerationTests")
        if "DIAG_Phase10GenerationTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase10GenerationInterfaces")
        if "DOC_Phase10GenerationInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase10GenerationFunctions")
        if "DOC_Phase10GenerationFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    conditional_rule_count = sum(
        len(rules)
        for rules in output.conditional_formatting._cf_rules.values()
    )

    expected_interface_names = {
        "GEN_IRHeaders",
        "GEN_IRTable",
        "GEN_IRSpillAnchor",
        "GEN_SymbolMapHeaders",
        "GEN_SymbolMap",
        "GEN_SymbolMapSpillAnchor",
        "GEN_SelectedTarget",
        "GEN_TargetSelector",
        "GEN_MinifiedOutput",
        "GEN_PrettyOutput",
        "GEN_BytecodeOutput",
        "GEN_JSONOutput",
        "GEN_FinalOutputCell",
        "GEN_ClipboardReadyCell",
        "GEN_IRInstructionCount",
        "GEN_SymbolCompressionCount",
        "GEN_FinalOutputLength",
    }

    checks = {
        "path": str(path),
        "phase9_regression_pass": bool(phase9_checks.get("phase9_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "output_binary_sheet_protected": bool(output.protection.sheet),
        "ir_headers": [output.cell(1, col).value for col in range(1, 8)] == IR_HEADERS,
        "symbol_map_headers": [output.cell(1, col).value for col in range(9, 11)] == SYMBOL_MAP_HEADERS,
        "ir_formula": output["A2"].value == "=FN_IR_Generate(OPT_NodeSpillAnchor#)",
        "symbol_map_formula": output["I2"].value == "=FN_Gen_SymbolMap(SYM_SymbolSpillAnchor#)",
        "target_selector_formula": output["L2"].value == "=UI_TargetOutputFormat",
        "minified_formula": output["L4"].value == "=FN_Gen_Minified(OPT_NodeSpillAnchor#,I2#)",
        "pretty_formula": output["L5"].value == "=FN_Gen_Pretty(OPT_NodeSpillAnchor#)",
        "bytecode_formula": output["L6"].value == "=FN_Gen_Bytecode(A2#)",
        "json_formula": output["L7"].value == "=FN_Gen_JSON(OPT_NodeSpillAnchor#)",
        "final_output_formula": output["L9"].value == "=FN_Gen_SelectTarget(L2,L4,L5,L6,L7)",
        "metrics_present": all(output[cell].value is not None for cell in ["Q2", "Q3", "Q4", "Q5"]),
        "editor_target_selector_validation": has_validation(editor, "G2", "list", '"Minified,Pretty,Bytecode,JSON"'),
        "editor_target_selector_unlocked": not editor["G2"].protection.locked,
        "generation_functions_defined": all(defined_lambda_exists(wb, name) for name in GENERATION_FUNCTION_NAMES),
        "generation_function_count": len(GENERATION_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in GENERATION_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "ir_opcode_mapping_present": all(
            text in generation_functions.get("FN_IR_Opcode", "")
            for text in ["BINARY_EXPR", "CALL_EXPR", "RETURN_STMT", "WHILE_STMT"]
        ),
        "ir_generation_uses_optimized_ast_metadata": all(
            text in generation_functions.get("FN_IR_Generate", "")
            for text in ["FN_IR_Opcode", "FN_IR_Operand1", "LEX_FilteredTokenStream", "HSTACK"]
        ),
        "symbol_compression_present": all(
            text in generation_functions.get("FN_Gen_SymbolMap", "")
            for text in ["UNIQUE", '"a"&SEQUENCE']
        )
        and "FN_Gen_CompressName" in generation_functions.get("FN_Gen_NodeLexeme", ""),
        "all_target_emitters_present": all(
            name in generation_functions
            for name in [
                "FN_Gen_Minified",
                "FN_Gen_Pretty",
                "FN_Gen_Bytecode",
                "FN_Gen_JSON",
            ]
        ),
        "bytecode_uses_ir": "FN_Ser_EncodeBytecode" in generation_functions.get("FN_Gen_Bytecode", ""),
        "json_emitter_nonrecursive": "BYROW" in generation_functions.get("FN_Gen_JSON", "")
        and "FN_Gen_JSON(" not in generation_functions.get("FN_Gen_JSON", "").replace("FN_Gen_JSON", "", 1),
        "target_selection_present": all(
            text in generation_functions.get("FN_Gen_SelectTarget", "")
            for text in ["Minified", "Pretty", "Bytecode", "JSON"]
        ),
        "phase10_defined_names_present": all(name in wb.defined_names for name in PHASE10_DEFINED_NAMES),
        "phase10_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "ir_interface_frozen": defined_name_matches(
            wb,
            "GEN_IRTable",
            "Output_Binary",
            f"$A$2:$G${IR_INTERFACE_LAST_ROW}",
        ),
        "symbol_map_interface_frozen": defined_name_matches(
            wb,
            "GEN_SymbolMap",
            "Output_Binary",
            f"$I$2:$J${SYMBOL_MAP_INTERFACE_LAST_ROW}",
        ),
        "clipboard_output_frozen": defined_name_matches(
            wb,
            "GEN_FinalOutputCell",
            "Output_Binary",
            "$L$9",
        ),
        "conditional_formatting_rules": conditional_rule_count >= 3,
        "documentation_phase10_interfaces": "DOC_Phase10GenerationInterfaces" in docs.tables,
        "documentation_phase10_functions": "DOC_Phase10GenerationFunctions" in docs.tables,
        "documentation_phase10_gate": "DOC_Phase10Gate" in docs.tables,
        "documented_interfaces": {
            "GEN_IRTable",
            "GEN_SymbolMap",
            "GEN_TargetSelector",
            "GEN_FinalOutputCell",
        }.issubset(documented_interfaces),
        "documented_functions": set(GENERATION_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase10_tests": "DIAG_Phase10GenerationTests" in diagnostics.tables,
        "one_test_per_generation_function": set(GENERATION_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(GENERATION_FUNCTION_NAMES),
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
    checks["phase10_pass"] = all(
        [
            checks["phase9_regression_pass"],
            checks["sheets_match"],
            checks["output_binary_sheet_protected"],
            checks["ir_headers"],
            checks["symbol_map_headers"],
            checks["ir_formula"],
            checks["symbol_map_formula"],
            checks["target_selector_formula"],
            checks["minified_formula"],
            checks["pretty_formula"],
            checks["bytecode_formula"],
            checks["json_formula"],
            checks["final_output_formula"],
            checks["metrics_present"],
            checks["editor_target_selector_validation"],
            checks["editor_target_selector_unlocked"],
            checks["generation_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["ir_opcode_mapping_present"],
            checks["ir_generation_uses_optimized_ast_metadata"],
            checks["symbol_compression_present"],
            checks["all_target_emitters_present"],
            checks["bytecode_uses_ir"],
            checks["json_emitter_nonrecursive"],
            checks["target_selection_present"],
            checks["phase10_defined_names_present"],
            checks["phase10_names_resolve"],
            checks["ir_interface_frozen"],
            checks["symbol_map_interface_frozen"],
            checks["clipboard_output_frozen"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase10_interfaces"],
            checks["documentation_phase10_functions"],
            checks["documentation_phase10_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase10_tests"],
            checks["one_test_per_generation_function"],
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
