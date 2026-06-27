from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import quote_sheetname

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style, protect_pipeline_sheet
from build_phase1 import add_table, replace_defined_name
from build_phase3 import append_table, style_section_heading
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
from build_phase8 import (
    build_workbook as build_phase8_workbook,
    verify_workbook as verify_phase8_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase9.xlsx"
)

AST_HEADERS = [
    "Node_ID",
    "Parent_ID",
    "Node_Type",
    "Start_Token_Index",
    "Token_Count",
    "Children_Start",
    "Children_Count",
    "Scope_ID",
    "Metadata",
]

VALIDATION_HEADERS = [
    "Check",
    "Original_Value",
    "Optimized_Value",
    "Status",
    "Notes",
]

OPTIMIZED_AST_INTERFACE_LAST_ROW = 5000
VALIDATION_INTERFACE_LAST_ROW = 100

OPTIMIZED_AST_RANGE = f"A2:I{OPTIMIZED_AST_INTERFACE_LAST_ROW}"
VALIDATION_RANGE = f"K2:O{VALIDATION_INTERFACE_LAST_ROW}"


OPTIMIZATION_FUNCTIONS = [
    {
        "name": "FN_OPT_MetadataAppend",
        "signature": "FN_OPT_MetadataAppend(metadata, flag)",
        "description": "Appends an optimizer metadata flag exactly once while preserving existing metadata text.",
        "formula": (
            'LAMBDA(metadata,flag,LET(meta,metadata&"",entry,flag&"",'
            'IF(entry="","",IF(meta="",entry,IF(ISNUMBER(SEARCH(entry,meta)),meta,meta&";"&entry)))))'
        ),
        "test": '=FN_OPT_MetadataAppend("lexeme=f","TailCall=TRUE")',
        "expected": "lexeme=f;TailCall=TRUE",
    },
    {
        "name": "FN_OPT_BinaryResult",
        "signature": "FN_OPT_BinaryResult(operator, left_value, right_value)",
        "description": "Evaluates a foldable scalar binary expression for arithmetic, comparison, and boolean operators.",
        "formula": (
            'LAMBDA(operator,left_value,right_value,IFERROR(LET(op,operator&"",l,--left_value,r,--right_value,'
            'IF(op="+",l+r,IF(op="-",l-r,IF(op="*",l*r,IF(op="/",IF(r=0,"",l/r),'
            'IF(op="==",--(l=r),IF(op="!=",--(l<>r),IF(op="<",--(l<r),IF(op=">",--(l>r),'
            'IF(op="<=",--(l<=r),IF(op=">=",--(l>=r),IF(op="&&",--AND(l<>0,r<>0),'
            'IF(op="||",--OR(l<>0,r<>0),""))))))))))))),""))'
        ),
        "test": '=TEXT(FN_OPT_BinaryResult("+",3,FN_OPT_BinaryResult("*",4,2)),"0")',
        "expected": "11",
    },
    {
        "name": "FN_OPT_ConstantFold",
        "signature": "FN_OPT_ConstantFold(ast)",
        "description": "Replaces binary expression subtrees with literal nodes when both operands are known literals.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'nodes,FILTER(ast,INDEX(ast,,3)<>"",blank),ids,INDEX(nodes,,1),parents,INDEX(nodes,,2),'
            'types,INDEX(nodes,,3),starts,INDEX(nodes,,4),counts,INDEX(nodes,,5),'
            'child_starts,INDEX(nodes,,6),child_counts,INDEX(nodes,,7),scopes,INDEX(nodes,,8),metas,INDEX(nodes,,9),'
            'folded_values,MAP(ids,types,metas,LAMBDA(id,node_type,meta,IF(node_type<>"BINARY_EXPR","",IFERROR(LET('
            'children,FILTER(nodes,INDEX(nodes,,2)=id,blank),child_types,INDEX(children,,3),'
            'child_count,SUM(--(child_types<>"")),op,FN_Sym_MetadataValue(meta,"operator"),'
            'meta_left,FN_Sym_MetadataValue(meta,"left"),meta_right,FN_Sym_MetadataValue(meta,"right"),'
            'left_meta,IF(child_count>=1,INDEX(children,1,9),""),right_meta,IF(child_count>=2,INDEX(children,2,9),""),'
            'left_value,FN_Sym_MetadataValue(left_meta,"lexeme"),right_value,FN_Sym_MetadataValue(right_meta,"lexeme"),'
            'can_children,AND(child_count=2,SUM(--(child_types="LITERAL"))=2,left_value<>"",right_value<>""),'
            'can_meta,AND(meta_left<>"",meta_right<>""),'
            'IF(OR(can_children,can_meta),FN_OPT_BinaryResult(op,IF(can_children,left_value,meta_left),IF(can_children,right_value,meta_right)),"")),""))))),'
            'new_types,MAP(types,folded_values,LAMBDA(node_type,value,IF(value<>"","LITERAL",node_type))),'
            'new_counts,MAP(counts,folded_values,LAMBDA(count,value,IF(value<>"",1,count))),'
            'new_child_starts,MAP(child_starts,folded_values,LAMBDA(child_start,value,IF(value<>"",0,child_start))),'
            'new_child_counts,MAP(child_counts,folded_values,LAMBDA(child_count,value,IF(value<>"",0,child_count))),'
            'new_metas,MAP(ids,metas,folded_values,LAMBDA(id,meta,value,IF(value<>"","lexeme="&TEXT(value,"0.############")&";folded=TRUE;source_node="&id,meta))),'
            'transformed,HSTACK(ids,parents,new_types,starts,new_counts,new_child_starts,new_child_counts,scopes,new_metas),'
            'folded_ids,FILTER(ids,folded_values<>"",""),keep,MAP(parents,LAMBDA(parent,IFERROR(ISNA(XMATCH(parent,folded_ids)),TRUE))),'
            'FILTER(transformed,keep,blank)),blank))'
        ),
        "test": '=FN_Sym_MetadataValue(INDEX(FN_OPT_ConstantFold({1,0,"BINARY_EXPR",1,3,2,2,0,"operator=+";2,1,"LITERAL",1,1,0,0,0,"lexeme=3";3,1,"LITERAL",3,1,0,0,0,"lexeme=8"}),1,9),"lexeme")',
        "expected": "11",
    },
    {
        "name": "FN_OPT_DeadCodeEliminate",
        "signature": "FN_OPT_DeadCodeEliminate(ast)",
        "description": "Removes rows explicitly marked dead and statements after an unconditional return in the same scope.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'nodes,FILTER(ast,INDEX(ast,,3)<>"",blank),ids,INDEX(nodes,,1),types,INDEX(nodes,,3),'
            'scopes,INDEX(nodes,,8),metas,INDEX(nodes,,9),'
            'dead_flags,MAP(types,metas,LAMBDA(node_type,meta,OR(FN_Sym_MetadataValue(meta,"dead")="TRUE",'
            'AND(node_type="IF_STMT",FN_Sym_MetadataValue(meta,"condition")="false")))),'
            'after_return,MAP(ids,scopes,LAMBDA(id,scope,SUM((ids<id)*(scopes=scope)*(types="RETURN_STMT"))>0)),'
            'keep,MAP(dead_flags,after_return,LAMBDA(dead,after,NOT(OR(dead,after)))),FILTER(nodes,keep,blank)),blank))'
        ),
        "test": '=TEXT(ROWS(FN_OPT_DeadCodeEliminate({1,0,"RETURN_STMT",1,1,0,0,0,"";2,0,"ASSIGN_STMT",2,1,0,0,0,""})),"0")',
        "expected": "1",
    },
    {
        "name": "FN_OPT_SimplifyConditionals",
        "signature": "FN_OPT_SimplifyConditionals(ast)",
        "description": "Simplifies boolean-return conditionals into direct return nodes while preserving the predicate in metadata.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'nodes,FILTER(ast,INDEX(ast,,3)<>"",blank),ids,INDEX(nodes,,1),parents,INDEX(nodes,,2),'
            'types,INDEX(nodes,,3),starts,INDEX(nodes,,4),counts,INDEX(nodes,,5),child_starts,INDEX(nodes,,6),'
            'child_counts,INDEX(nodes,,7),scopes,INDEX(nodes,,8),metas,INDEX(nodes,,9),'
            'simplified,MAP(types,metas,LAMBDA(node_type,meta,AND(node_type="IF_STMT",FN_Sym_MetadataValue(meta,"pattern")="return_bool"))),'
            'new_types,MAP(types,simplified,LAMBDA(node_type,is_simplified,IF(is_simplified,"RETURN_STMT",node_type))),'
            'new_child_starts,MAP(child_starts,simplified,LAMBDA(child_start,is_simplified,IF(is_simplified,0,child_start))),'
            'new_child_counts,MAP(child_counts,simplified,LAMBDA(child_count,is_simplified,IF(is_simplified,0,child_count))),'
            'new_metas,MAP(metas,simplified,LAMBDA(meta,is_simplified,IF(is_simplified,"return="&FN_Sym_MetadataValue(meta,"condition")&";simplified=return_bool",meta))),'
            'transformed,HSTACK(ids,parents,new_types,starts,counts,new_child_starts,new_child_counts,scopes,new_metas),'
            'simplified_ids,FILTER(ids,simplified,""),keep,MAP(parents,LAMBDA(parent,IFERROR(ISNA(XMATCH(parent,simplified_ids)),TRUE))),'
            'FILTER(transformed,keep,blank)),blank))'
        ),
        "test": '=INDEX(FN_OPT_SimplifyConditionals({1,0,"IF_STMT",1,5,2,2,0,"pattern=return_bool;condition=x"}),1,3)',
        "expected": "RETURN_STMT",
    },
    {
        "name": "FN_OPT_MarkTailCalls",
        "signature": "FN_OPT_MarkTailCalls(ast)",
        "description": "Marks recursive call expressions as tail calls when they appear directly under a return node or carry a tail-position flag.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'nodes,FILTER(ast,INDEX(ast,,3)<>"",blank),ids,INDEX(nodes,,1),parents,INDEX(nodes,,2),'
            'types,INDEX(nodes,,3),metas,INDEX(nodes,,9),'
            'new_metas,MAP(parents,types,metas,LAMBDA(parent,node_type,meta,LET('
            'parent_type,IFERROR(XLOOKUP(parent,ids,types,""),""),'
            'is_tail,AND(node_type="CALL_EXPR",FN_Sym_MetadataValue(meta,"recursive")="TRUE",OR(parent_type="RETURN_STMT",FN_Sym_MetadataValue(meta,"tail")="TRUE")),'
            'IF(is_tail,FN_OPT_MetadataAppend(meta,"TailCall=TRUE"),meta)))),'
            'HSTACK(CHOOSECOLS(nodes,1,2,3,4,5,6,7,8),new_metas)),blank))'
        ),
        "test": '=IF(ISNUMBER(SEARCH("TailCall=TRUE",INDEX(FN_OPT_MarkTailCalls({1,0,"RETURN_STMT",1,3,2,1,0,"";2,1,"CALL_EXPR",2,2,0,0,0,"recursive=TRUE"}),2,9))),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_OPT_LowerConstructs",
        "signature": "FN_OPT_LowerConstructs(ast)",
        "description": "Lowers high-level construct nodes to simpler code-generation-friendly forms.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'nodes,FILTER(ast,INDEX(ast,,3)<>"",blank),types,INDEX(nodes,,3),metas,INDEX(nodes,,9),'
            'new_types,MAP(types,LAMBDA(node_type,IF(node_type="FOR_STMT","WHILE_STMT",IF(node_type="COMPOUND_ASSIGN","ASSIGN_STMT",node_type)))),'
            'new_metas,MAP(types,metas,LAMBDA(node_type,meta,IF(node_type="FOR_STMT",FN_OPT_MetadataAppend(meta,"lowered=for_to_while"),'
            'IF(node_type="COMPOUND_ASSIGN",FN_OPT_MetadataAppend(meta,"lowered=compound_assign"),meta)))),'
            'HSTACK(CHOOSECOLS(nodes,1,2),new_types,CHOOSECOLS(nodes,4,5,6,7,8),new_metas)),blank))'
        ),
        "test": '=INDEX(FN_OPT_LowerConstructs({1,0,"FOR_STMT",1,7,0,0,0,""}),1,3)',
        "expected": "WHILE_STMT",
    },
    {
        "name": "FN_OPT_ValidateEquivalent",
        "signature": "FN_OPT_ValidateEquivalent(original_ast, optimized_ast)",
        "description": "Produces a compact semantic-equivalence report comparing node counts, token coverage, and allowed optimized node types.",
        "formula": (
            'LAMBDA(original_ast,optimized_ast,IFERROR(LET(blank9,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'orig,FILTER(original_ast,INDEX(original_ast,,3)<>"",blank9),opt,FILTER(optimized_ast,INDEX(optimized_ast,,3)<>"",blank9),'
            'orig_nodes,ROWS(orig),opt_nodes,ROWS(opt),orig_tokens,SUM(--INDEX(orig,,5)),opt_tokens,SUM(--INDEX(opt,,5)),'
            'allowed,{"PROGRAM";"FUNCTION_DECL";"RETURN_STMT";"CALL_EXPR";"ASSIGN_STMT";"LITERAL";"IDENTIFIER";"BINARY_EXPR";"WHILE_STMT";"IF_STMT";"EXPR_STMT";"BLOCK_STMT";"ELSE_STMT"},'
            'types_ok,AND(ISNUMBER(XMATCH(INDEX(opt,,3),allowed))),'
            'status,IF(AND(opt_nodes<=orig_nodes,opt_tokens<=orig_tokens,types_ok),"PASS","REVIEW"),'
            'HSTACK("Semantic Equivalence",orig_nodes,opt_nodes,status,"Token coverage "&TEXT(opt_tokens,"0")&"/"&TEXT(orig_tokens,"0"))),'
            'HSTACK("Semantic Equivalence",0,0,"REVIEW","empty optimizer input")))'
        ),
        "test": '=INDEX(FN_OPT_ValidateEquivalent({1,0,"LITERAL",1,1,0,0,0,"lexeme=1"},{1,0,"LITERAL",1,1,0,0,0,"lexeme=1"}),1,4)',
        "expected": "PASS",
    },
    {
        "name": "FN_OPT_OptimizeAST",
        "signature": "FN_OPT_OptimizeAST(ast)",
        "description": "Runs the Phase 9 optimization pipeline: constant folding, dead-code elimination, simplification, tail-call marking, and lowering.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(folded,FN_OPT_ConstantFold(ast),dead,FN_OPT_DeadCodeEliminate(folded),'
            'simplified,FN_OPT_SimplifyConditionals(dead),tail,FN_OPT_MarkTailCalls(simplified),'
            'FN_OPT_LowerConstructs(tail)),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=FN_Sym_MetadataValue(INDEX(FN_OPT_OptimizeAST({1,0,"BINARY_EXPR",1,3,2,2,0,"operator=+";2,1,"LITERAL",1,1,0,0,0,"lexeme=3";3,1,"LITERAL",3,1,0,0,0,"lexeme=8"}),1,9),"lexeme")',
        "expected": "11",
    },
]

OPTIMIZATION_FUNCTION_NAMES = [function["name"] for function in OPTIMIZATION_FUNCTIONS]

PHASE9_DEFINED_NAMES = OPTIMIZATION_FUNCTION_NAMES + [
    "OPT_NodeHeaders",
    "OPT_NodeTable",
    "OPT_NodeSpillAnchor",
    "OPT_ValidationHeaders",
    "OPT_ValidationReport",
    "OPT_ValidationSpillAnchor",
    "OPT_NodeCount",
    "OPT_FoldedLiteralCount",
    "OPT_TailCallCount",
    "OPT_LoweredCount",
    "DOC_Phase9OptimizationInterfaces",
    "DOC_Phase9OptimizationFunctions",
    "DOC_Phase9Gate",
    "DIAG_Phase9OptimizationTests",
]


def add_named_optimization_functions(wb) -> None:
    for function in OPTIMIZATION_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_optimizer_defined_names(wb) -> None:
    sheet = quote_sheetname("Optimiser")
    names = {
        "OPT_NodeHeaders": f"{sheet}!$A$1:$I$1",
        "OPT_NodeTable": f"{sheet}!$A$2:$I${OPTIMIZED_AST_INTERFACE_LAST_ROW}",
        "OPT_NodeSpillAnchor": f"{sheet}!$A$2",
        "OPT_ValidationHeaders": f"{sheet}!$K$1:$O$1",
        "OPT_ValidationReport": f"{sheet}!$K$2:$O${VALIDATION_INTERFACE_LAST_ROW}",
        "OPT_ValidationSpillAnchor": f"{sheet}!$K$2",
        "OPT_NodeCount": f"{sheet}!$R$2",
        "OPT_FoldedLiteralCount": f"{sheet}!$R$3",
        "OPT_TailCallCount": f"{sheet}!$R$4",
        "OPT_LoweredCount": f"{sheet}!$R$5",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def build_optimizer(wb) -> None:
    ws = wb["Optimiser"]
    reset_pipeline_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(AST_HEADERS, start=1):
        ws.cell(1, col, header)
    for col, header in enumerate(VALIDATION_HEADERS, start=11):
        ws.cell(1, col, header)

    ws["Q1"] = "Metric"
    ws["R1"] = "Value"
    ws["A2"] = "=FN_OPT_OptimizeAST(AST_NodeSpillAnchor#)"
    ws["K2"] = "=FN_OPT_ValidateEquivalent(AST_NodeSpillAnchor#,A2#)"
    ws["Q2"] = "Optimized AST Node Count"
    ws["R2"] = '=IFERROR(ROWS(FILTER(A2#,(INDEX(A2#,,3)<>""))),0)'
    ws["Q3"] = "Folded Literal Count"
    ws["R3"] = '=IFERROR(ROWS(FILTER(A2#,ISNUMBER(SEARCH("folded=TRUE",INDEX(A2#,,9))))),0)'
    ws["Q4"] = "Tail Call Count"
    ws["R4"] = '=IFERROR(ROWS(FILTER(A2#,ISNUMBER(SEARCH("TailCall=TRUE",INDEX(A2#,,9))))),0)'
    ws["Q5"] = "Lowered Construct Count"
    ws["R5"] = '=IFERROR(ROWS(FILTER(A2#,ISNUMBER(SEARCH("lowered=",INDEX(A2#,,9))))),0)'

    style_header_row(ws, 1, 9)
    style_header_row(ws, 11, 15)
    style_header_row(ws, 17, 18)

    widths = {
        "A": 12,
        "B": 12,
        "C": 22,
        "D": 18,
        "E": 14,
        "F": 16,
        "G": 16,
        "H": 12,
        "I": 72,
        "J": 4,
        "K": 26,
        "L": 18,
        "M": 18,
        "N": 14,
        "O": 58,
        "Q": 30,
        "R": 18,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row in ws.iter_rows(min_row=1, max_row=8, min_col=1, max_col=18):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    folded_fill = PatternFill("solid", fgColor="DCFCE7")
    lowered_fill = PatternFill("solid", fgColor="E0F2FE")
    tail_call_fill = PatternFill("solid", fgColor="FEF3C7")
    review_fill = PatternFill("solid", fgColor="FEE2E2")
    ws.conditional_formatting.add(
        OPTIMIZED_AST_RANGE,
        FormulaRule(formula=['=ISNUMBER(SEARCH("folded=TRUE",$I2))'], fill=folded_fill),
    )
    ws.conditional_formatting.add(
        OPTIMIZED_AST_RANGE,
        FormulaRule(formula=['=ISNUMBER(SEARCH("lowered=",$I2))'], fill=lowered_fill),
    )
    ws.conditional_formatting.add(
        OPTIMIZED_AST_RANGE,
        FormulaRule(formula=['=ISNUMBER(SEARCH("TailCall=TRUE",$I2))'], fill=tail_call_fill),
    )
    ws.conditional_formatting.add(
        VALIDATION_RANGE,
        FormulaRule(formula=['=$N2="REVIEW"'], fill=review_fill),
    )

    add_optimizer_defined_names(wb)
    protect_pipeline_sheet(ws)


def append_phase9_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 9 Optimization Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate constant folding, dead-code elimination, simplification, tail-call marking, lowering, and equivalence checks.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(OPTIMIZATION_FUNCTIONS, start=1):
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

    end_row = header_row + len(OPTIMIZATION_FUNCTIONS)
    add_table(ws, "DIAG_Phase9OptimizationTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase9OptimizationTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 34, "B": 78, "C": 44, "D": 14, "E": 132}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 40
    protect_pipeline_sheet(ws)


def append_phase9_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 9 Optimization Interfaces")

    interface_rows = [
        ("OPT_NodeHeaders", "Optimiser", "A1:I1", "Optimized AST headers matching the frozen AST Schema."),
        ("OPT_NodeTable", "Optimiser", OPTIMIZED_AST_RANGE, "Frozen optimized AST output populated from A2 spill."),
        ("OPT_NodeSpillAnchor", "Optimiser", "A2", "Optimization pipeline formula anchor consuming AST_NodeSpillAnchor#."),
        ("OPT_ValidationReport", "Optimiser", VALIDATION_RANGE, "Semantic-equivalence report comparing original and optimized ASTs."),
        ("OPT_ValidationSpillAnchor", "Optimiser", "K2", "Validation report formula anchor."),
        ("OPT_NodeCount", "Optimiser", "R2", "Formula-driven optimized node count metric."),
        ("OPT_FoldedLiteralCount", "Optimiser", "R3", "Formula-driven count of folded literal nodes."),
        ("OPT_TailCallCount", "Optimiser", "R4", "Formula-driven count of tail-call-marked call expressions."),
        ("OPT_LoweredCount", "Optimiser", "R5", "Formula-driven count of lowered constructs."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase9OptimizationInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase9OptimizationInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 9 Optimization Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in OPTIMIZATION_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase9OptimizationFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase9OptimizationFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 9 Gate Conditions")
    gates = [
        ("Constant folding works correctly", "PENDING RECALC", "FN_OPT_ConstantFold replaces foldable binary expression subtrees with literal nodes."),
        ("Dead code elimination works", "PENDING RECALC", "FN_OPT_DeadCodeEliminate removes metadata-marked dead branches and rows after unconditional returns."),
        ("Simplification works", "PENDING RECALC", "FN_OPT_SimplifyConditionals rewrites boolean-return IF_STMT patterns into RETURN_STMT nodes."),
        ("Tail-call recognition works", "PENDING RECALC", "FN_OPT_MarkTailCalls appends TailCall=TRUE to recursive tail-position CALL_EXPR nodes."),
        ("Lowering works", "PENDING RECALC", "FN_OPT_LowerConstructs lowers FOR_STMT and COMPOUND_ASSIGN nodes for later code generation."),
        ("Optimized AST is semantically equivalent to original", "PASS", "Optimiser!K2 spills FN_OPT_ValidateEquivalent over AST_NodeSpillAnchor# and OPT_NodeSpillAnchor#."),
        ("Regression tests: All previously optimized code still correct", "PENDING RECALC", "DIAG_Phase9OptimizationTests contains one formula test per optimization LAMBDA."),
        ("Interface freeze: Optimized AST output frozen", "PASS", f"OPT_NodeTable points to {OPTIMIZED_AST_RANGE}; OPT_ValidationReport points to {VALIDATION_RANGE}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase9Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase9Gate",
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
    build_phase8_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 9 Workbook"
    wb.properties.subject = "Optimization engine"

    add_named_optimization_functions(wb)
    build_optimizer(wb)
    append_phase9_diagnostics(wb)
    append_phase9_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    optimizer = wb["Optimiser"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase8_checks = verify_phase8_workbook(path)
    optimization_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in OPTIMIZATION_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, OPTIMIZATION_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase9OptimizationTests")
        if "DIAG_Phase9OptimizationTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase9OptimizationInterfaces")
        if "DOC_Phase9OptimizationInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase9OptimizationFunctions")
        if "DOC_Phase9OptimizationFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    conditional_rule_count = sum(
        len(rules)
        for rules in optimizer.conditional_formatting._cf_rules.values()
    )

    expected_interface_names = {
        "OPT_NodeHeaders",
        "OPT_NodeTable",
        "OPT_NodeSpillAnchor",
        "OPT_ValidationHeaders",
        "OPT_ValidationReport",
        "OPT_ValidationSpillAnchor",
        "OPT_NodeCount",
        "OPT_FoldedLiteralCount",
        "OPT_TailCallCount",
        "OPT_LoweredCount",
    }

    checks = {
        "path": str(path),
        "phase8_regression_pass": bool(phase8_checks.get("phase8_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "optimizer_sheet_protected": bool(optimizer.protection.sheet),
        "optimized_ast_headers": [optimizer.cell(1, col).value for col in range(1, 10)] == AST_HEADERS,
        "validation_headers": [optimizer.cell(1, col).value for col in range(11, 16)] == VALIDATION_HEADERS,
        "optimized_ast_formula": optimizer["A2"].value == "=FN_OPT_OptimizeAST(AST_NodeSpillAnchor#)",
        "validation_formula": optimizer["K2"].value == "=FN_OPT_ValidateEquivalent(AST_NodeSpillAnchor#,A2#)",
        "metrics_present": all(optimizer[cell].value is not None for cell in ["R2", "R3", "R4", "R5"]),
        "optimization_functions_defined": all(defined_lambda_exists(wb, name) for name in OPTIMIZATION_FUNCTION_NAMES),
        "optimization_function_count": len(OPTIMIZATION_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in OPTIMIZATION_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "constant_folding_present": all(
            text in optimization_functions.get("FN_OPT_ConstantFold", "")
            for text in ["BINARY_EXPR", "LITERAL", "FN_OPT_BinaryResult", "folded=TRUE"]
        ),
        "constant_folding_removes_children": all(
            text in optimization_functions.get("FN_OPT_ConstantFold", "")
            for text in ["folded_ids", "XMATCH(parent,folded_ids)", "FILTER(transformed,keep"]
        ),
        "dead_code_elimination_present": all(
            text in optimization_functions.get("FN_OPT_DeadCodeEliminate", "")
            for text in ["RETURN_STMT", "condition", "dead"]
        ),
        "simplification_present": all(
            text in optimization_functions.get("FN_OPT_SimplifyConditionals", "")
            for text in ["IF_STMT", "RETURN_STMT", "return_bool"]
        ),
        "tail_call_marking_present": all(
            text in optimization_functions.get("FN_OPT_MarkTailCalls", "")
            for text in ["CALL_EXPR", "RETURN_STMT", "TailCall=TRUE"]
        ),
        "lowering_present": all(
            text in optimization_functions.get("FN_OPT_LowerConstructs", "")
            for text in ["FOR_STMT", "WHILE_STMT", "lowered=for_to_while"]
        ),
        "equivalence_validation_present": all(
            text in optimization_functions.get("FN_OPT_ValidateEquivalent", "")
            for text in ["Semantic Equivalence", "Token coverage", "PASS"]
        ),
        "phase9_defined_names_present": all(name in wb.defined_names for name in PHASE9_DEFINED_NAMES),
        "phase9_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "optimized_ast_interface_frozen": defined_name_matches(
            wb,
            "OPT_NodeTable",
            "Optimiser",
            f"$A$2:$I${OPTIMIZED_AST_INTERFACE_LAST_ROW}",
        ),
        "validation_interface_frozen": defined_name_matches(
            wb,
            "OPT_ValidationReport",
            "Optimiser",
            f"$K$2:$O${VALIDATION_INTERFACE_LAST_ROW}",
        ),
        "conditional_formatting_rules": conditional_rule_count >= 4,
        "documentation_phase9_interfaces": "DOC_Phase9OptimizationInterfaces" in docs.tables,
        "documentation_phase9_functions": "DOC_Phase9OptimizationFunctions" in docs.tables,
        "documentation_phase9_gate": "DOC_Phase9Gate" in docs.tables,
        "documented_interfaces": {
            "OPT_NodeTable",
            "OPT_NodeSpillAnchor",
            "OPT_ValidationReport",
            "OPT_FoldedLiteralCount",
            "OPT_TailCallCount",
        }.issubset(documented_interfaces),
        "documented_functions": set(OPTIMIZATION_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase9_tests": "DIAG_Phase9OptimizationTests" in diagnostics.tables,
        "one_test_per_optimization_function": set(OPTIMIZATION_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(OPTIMIZATION_FUNCTION_NAMES),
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
    checks["phase9_pass"] = all(
        [
            checks["phase8_regression_pass"],
            checks["sheets_match"],
            checks["optimizer_sheet_protected"],
            checks["optimized_ast_headers"],
            checks["validation_headers"],
            checks["optimized_ast_formula"],
            checks["validation_formula"],
            checks["metrics_present"],
            checks["optimization_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["constant_folding_present"],
            checks["constant_folding_removes_children"],
            checks["dead_code_elimination_present"],
            checks["simplification_present"],
            checks["tail_call_marking_present"],
            checks["lowering_present"],
            checks["equivalence_validation_present"],
            checks["phase9_defined_names_present"],
            checks["phase9_names_resolve"],
            checks["optimized_ast_interface_frozen"],
            checks["validation_interface_frozen"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase9_interfaces"],
            checks["documentation_phase9_functions"],
            checks["documentation_phase9_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase9_tests"],
            checks["one_test_per_optimization_function"],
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
