from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, quote_sheetname, range_boundaries

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style, protect_pipeline_sheet
from build_phase1 import add_table, replace_defined_name
from build_phase3 import append_table, style_section_heading
from build_phase5 import (
    build_workbook as build_phase5_workbook,
    verify_workbook as verify_phase5_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase6.xlsx"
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

AST_INTERFACE_LAST_ROW = 5000
DIAGNOSTIC_INTERFACE_LAST_ROW = 1000

AST_NODE_RANGE = f"A2:I{AST_INTERFACE_LAST_ROW}"
AST_DIAGNOSTIC_RANGE = f"K2:S{DIAGNOSTIC_INTERFACE_LAST_ROW}"


AST_FUNCTIONS = [
    {
        "name": "FN_AST_Lookahead",
        "signature": "FN_AST_Lookahead(tokens, token_index, offset)",
        "description": "Returns a token row at token_index + offset, or a blank row when outside the token stream.",
        "formula": 'LAMBDA(tokens,token_index,offset,LET(pos,token_index+offset,IF(OR(pos<1,pos>ROWS(tokens)),MAKEARRAY(1,COLUMNS(tokens),LAMBDA(r,c,"")),INDEX(tokens,pos,0))))',
        "test": '=INDEX(FN_AST_Lookahead(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"print(42);"})),1,0),1,2)',
        "expected": "print",
    },
    {
        "name": "FN_AST_Consume",
        "signature": "FN_AST_Consume(state)",
        "description": "Advances the first field of a parser state row, preserving the remaining state fields.",
        "formula": "LAMBDA(state,HSTACK(INDEX(state,1,1)+1,DROP(state,,1)))",
        "test": '=TEXT(INDEX(FN_AST_Consume({1,"node","expr","0",""}),1,1),"0")',
        "expected": "2",
    },
    {
        "name": "FN_AST_Expect",
        "signature": "FN_AST_Expect(tokens, token_index, expected)",
        "description": "Checks whether the current token lexeme or token type matches expected and returns match state plus token row.",
        "formula": 'LAMBDA(tokens,token_index,expected,LET(row,FN_AST_Lookahead(tokens,token_index,0),lex,INDEX(row,1,2),typ,INDEX(row,1,3),matched,OR(lex=expected,typ=expected),HSTACK(matched,IF(matched,token_index+1,token_index),row)))',
        "test": '=IF(INDEX(FN_AST_Expect(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"print(42);"})),1,"print"),1,1),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_AST_AddNode",
        "signature": "FN_AST_AddNode(nodes, parent_id, node_type, start_token, token_count, children_start, children_count, scope_id, metadata)",
        "description": "Appends one AST Schema row with the next sequential Node_ID.",
        "formula": 'LAMBDA(nodes,parent_id,node_type,start_token,token_count,children_start,children_count,scope_id,metadata,LET(next_id,IFERROR(MAX(--INDEX(nodes,,1))+1,1),new_node,HSTACK(next_id,parent_id,node_type,start_token,token_count,children_start,children_count,scope_id,metadata),IF(COUNTA(nodes)=0,new_node,VSTACK(nodes,new_node))))',
        "test": '=INDEX(FN_AST_AddNode({1,0,"PROGRAM",1,1,0,0,0,""},1,"CALL_EXPR",2,3,0,0,0,""),2,3)',
        "expected": "CALL_EXPR",
    },
    {
        "name": "FN_AST_TokenScopeIDs",
        "signature": "FN_AST_TokenScopeIDs(tokens)",
        "description": "Computes block scope depth for every token using SCAN over braces.",
        "formula": 'LAMBDA(tokens,LET(lex,INDEX(tokens,,2),n,ROWS(lex),after,SCAN(0,lex,LAMBDA(scope,t,MAX(0,scope+(t="{")-(t="}")))),IF(n=1,0,VSTACK(0,DROP(after,-1)))))',
        "test": '=TEXTJOIN("|",TRUE,FN_AST_TokenScopeIDs(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"{ x = 1; }"}))))',
        "expected": "0|1|1|1|1|1",
    },
    {
        "name": "FN_AST_ClassifyStatement",
        "signature": "FN_AST_ClassifyStatement(tokens)",
        "description": "Classifies one statement chunk from its leading token and assignment operator presence.",
        "formula": 'LAMBDA(tokens,LET(lex,INDEX(tokens,,2),first,IFERROR(INDEX(lex,1),""),IF(first="function","FUNCTION_DECL",IF(first="if","IF_STMT",IF(first="while","WHILE_STMT",IF(first="return","RETURN_STMT",IF(first="print","CALL_EXPR",IF(ISNUMBER(XMATCH("=",lex)),"ASSIGN_STMT",IF(first="{","BLOCK_STMT",IF(first="else","ELSE_STMT","EXPR_STMT"))))))))))',
        "test": '=FN_AST_ClassifyStatement(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"return 5;"})))',
        "expected": "RETURN_STMT",
    },
    {
        "name": "FN_AST_StatementGroups",
        "signature": "FN_AST_StatementGroups(tokens)",
        "description": "Splits a token stream into top-level parser chunks using iterative brace and parenthesis depth scans.",
        "formula": (
            'LAMBDA(tokens,IFERROR(LET(clean,FILTER(tokens,INDEX(tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'lex,INDEX(clean,,2),n,IF(COUNTA(lex)=0,0,ROWS(clean)),'
            'IF(n=0,MAKEARRAY(1,7,LAMBDA(r,c,"")),LET(idx,SEQUENCE(n),'
            'brace_after,SCAN(0,lex,LAMBDA(depth,t,MAX(0,depth+(t="{")-(t="}")))),'
            'brace_before,IF(n=1,0,VSTACK(0,DROP(brace_after,-1))),'
            'paren_after,SCAN(0,lex,LAMBDA(depth,t,MAX(0,depth+(t="(")-(t=")")))),'
            'paren_before,IF(n=1,0,VSTACK(0,DROP(paren_after,-1))),'
            'end_mask,((lex=";")*(brace_before=0)*(paren_before=0))+((lex="}")*(brace_after=0)),'
            'raw_ends,FILTER(idx,end_mask,n),ends,IF(TAKE(raw_ends,-1)<n,VSTACK(raw_ends,n),raw_ends),'
            'starts,VSTACK(1,DROP(ends,-1)+1),counts,ends-starts+1,'
            'scopes,INDEX(FN_AST_TokenScopeIDs(clean),starts),'
            'kinds,MAP(starts,counts,LAMBDA(s,c,FN_AST_ClassifyStatement(TAKE(DROP(clean,s-1),c)))),'
            'metadata,MAP(starts,ends,LAMBDA(s,e,"tokens="&s&":"&e&";chunked=TRUE")),'
            'HSTACK(starts,ends,INDEX(INDEX(clean,,1),starts),counts,scopes,kinds,metadata))))),MAKEARRAY(1,7,LAMBDA(r,c,""))))'
        ),
        "test": '=TEXT(ROWS(FN_AST_StatementGroups(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"x = 1;";"print(x);"})))),"0")',
        "expected": "2",
    },
    {
        "name": "FN_AST_StatementExpressionTokens",
        "signature": "FN_AST_StatementExpressionTokens(tokens)",
        "description": "Extracts identifiers, literals, and configured operators from a statement chunk for expression parsing.",
        "formula": 'LAMBDA(tokens,IFERROR(LET(lex,INDEX(tokens,,2),typ,INDEX(tokens,,3),ops,DROP(INDEX(GRAM_Precedence,,1),1),keep,(typ="identifier")+(typ="literal")+((typ="operator")*ISNUMBER(XMATCH(lex,ops))),FILTER(tokens,keep,MAKEARRAY(1,7,LAMBDA(r,c,"")))),MAKEARRAY(1,7,LAMBDA(r,c,""))))',
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_AST_StatementExpressionTokens(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"x = 1;"}))),,2))',
        "expected": "x|=|1",
    },
    {
        "name": "FN_AST_ParseExpression",
        "signature": "FN_AST_ParseExpression(tokens, start_id, parent_id, scope_id)",
        "description": "Builds expression nodes iteratively by sorting configured operators from lowest to highest precedence.",
        "formula": (
            'LAMBDA(tokens,start_id,parent_id,scope_id,IFERROR(LET(clean,FILTER(tokens,INDEX(tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'lex,INDEX(clean,,2),typ,INDEX(clean,,3),n,IF(COUNTA(lex)=0,0,ROWS(clean)),'
            'IF(n=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),LET(opsList,DROP(INDEX(GRAM_Precedence,,1),1),precList,DROP(INDEX(GRAM_Precedence,,2),1),assocList,DROP(INDEX(GRAM_Precedence,,3),1),pos,SEQUENCE(n),'
            'opmask,(typ="operator")*ISNUMBER(XMATCH(lex,opsList)),operandmask,(typ="identifier")+(typ="literal"),'
            'ops,FILTER(HSTACK(clean,pos,XLOOKUP(lex,opsList,precList,0),XLOOKUP(lex,opsList,assocList,"L")),opmask,MAKEARRAY(1,10,LAMBDA(r,c,""))),'
            'operands,FILTER(HSTACK(clean,pos),operandmask,MAKEARRAY(1,8,LAMBDA(r,c,""))),'
            'op_count,IF(COUNTA(INDEX(ops,,2))=0,0,ROWS(ops)),operand_count,IF(COUNTA(INDEX(operands,,2))=0,0,ROWS(operands)),'
            'IF(op_count=0,IF(operand_count=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'HSTACK(start_id+SEQUENCE(operand_count)-1,MAKEARRAY(operand_count,1,LAMBDA(r,c,parent_id)),MAP(INDEX(operands,,3),LAMBDA(t,IF(t="literal","LITERAL","IDENTIFIER"))),INDEX(operands,,1),MAKEARRAY(operand_count,1,LAMBDA(r,c,1)),MAKEARRAY(operand_count,1,LAMBDA(r,c,0)),MAKEARRAY(operand_count,1,LAMBDA(r,c,0)),MAKEARRAY(operand_count,1,LAMBDA(r,c,scope_id)),"lexeme="&INDEX(operands,,2))),'
            'LET(sortedOps,SORTBY(ops,INDEX(ops,,9),1,IF(INDEX(ops,,10)="L",-INDEX(ops,,8),INDEX(ops,,8)),1),'
            'op_ids,start_id+SEQUENCE(op_count)-1,'
            'op_parents,IF(op_count=1,MAKEARRAY(op_count,1,LAMBDA(r,c,parent_id)),VSTACK(parent_id,DROP(op_ids,-1))),'
            'op_nodes,HSTACK(op_ids,op_parents,MAKEARRAY(op_count,1,LAMBDA(r,c,"BINARY_EXPR")),INDEX(sortedOps,,1),MAKEARRAY(op_count,1,LAMBDA(r,c,1)),MAKEARRAY(op_count,1,LAMBDA(r,c,start_id+op_count)),MAKEARRAY(op_count,1,LAMBDA(r,c,MAX(0,operand_count))),MAKEARRAY(op_count,1,LAMBDA(r,c,scope_id)),"operator="&INDEX(sortedOps,,2)&";precedence="&INDEX(sortedOps,,9)&";assoc="&INDEX(sortedOps,,10)),'
            'leaf_nodes,IF(operand_count=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),HSTACK(start_id+op_count+SEQUENCE(operand_count)-1,MAKEARRAY(operand_count,1,LAMBDA(r,c,INDEX(op_ids,op_count))),MAP(INDEX(operands,,3),LAMBDA(t,IF(t="literal","LITERAL","IDENTIFIER"))),INDEX(operands,,1),MAKEARRAY(operand_count,1,LAMBDA(r,c,1)),MAKEARRAY(operand_count,1,LAMBDA(r,c,0)),MAKEARRAY(operand_count,1,LAMBDA(r,c,0)),MAKEARRAY(operand_count,1,LAMBDA(r,c,scope_id)),"lexeme="&INDEX(operands,,2))),'
            'IF(operand_count=0,op_nodes,VSTACK(op_nodes,leaf_nodes))))))),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=LET(expr,FN_AST_StatementExpressionTokens(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"a + b * c;"}))),ast,FN_AST_ParseExpression(expr,1,0,0),TEXTJOIN("|",TRUE,INDEX(FILTER(ast,INDEX(ast,,3)="BINARY_EXPR"),,9)))',
        "expected": "operator=+;precedence=70;assoc=L|operator=*;precedence=80;assoc=L",
    },
    {
        "name": "FN_AST_ParseStatement",
        "signature": "FN_AST_ParseStatement(tokens, group, start_id, parent_id)",
        "description": "Parses one statement chunk into a statement root plus expression child nodes.",
        "formula": (
            'LAMBDA(tokens,group,start_id,parent_id,IFERROR(LET(s,INDEX(group,1,1),cnt,INDEX(group,1,4),start_token,INDEX(group,1,3),'
            'scope,INDEX(group,1,5),kind,INDEX(group,1,6),meta,INDEX(group,1,7),chunk,TAKE(DROP(tokens,s-1),cnt),'
            'expr,FN_AST_StatementExpressionTokens(chunk),children,FN_AST_ParseExpression(expr,start_id+1,start_id,scope),'
            'child_count,IFERROR(SUM(--(INDEX(children,,3)<>"")),0),'
            'node,HSTACK(start_id,parent_id,kind,start_token,cnt,IF(child_count>0,start_id+1,0),child_count,scope,meta&";state=[token_index,current_node,expected_next,scope_stack,node_list]"),'
            'IF(child_count>0,VSTACK(node,children),node)),HSTACK(start_id,parent_id,"ERROR",0,0,0,0,0,"ERR_PARSE_CHUNK")))'
        ),
        "test": '=LET(t,FN_Lex_FilterTokens(FN_Lex_SourceTokens({"return 5;"})),g,FN_AST_StatementGroups(t),INDEX(FN_AST_ParseStatement(t,INDEX(g,1,0),1,0),1,3))',
        "expected": "RETURN_STMT",
    },
    {
        "name": "FN_AST_ParseStatements",
        "signature": "FN_AST_ParseStatements(tokens, start_id, parent_id)",
        "description": "Uses REDUCE to parse statement chunks one at a time without recursion.",
        "formula": (
            'LAMBDA(tokens,start_id,parent_id,IFERROR(LET(groups,FN_AST_StatementGroups(tokens),group_count,IF(COUNTA(INDEX(groups,,1))=0,0,ROWS(groups)),'
            'IF(group_count=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),DROP(REDUCE(MAKEARRAY(1,9,LAMBDA(r,c,"")),SEQUENCE(group_count),'
            'LAMBDA(acc,i,LET(next_id,IFERROR(MAX(FILTER(--INDEX(acc,,1),INDEX(acc,,1)<>"")),start_id-1)+1,'
            'VSTACK(acc,FN_AST_ParseStatement(tokens,INDEX(groups,i,0),next_id,parent_id))))),1))),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=TEXT(ROWS(FN_AST_ParseStatements(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"return 5;"})),2,1)),"0")',
        "expected": "2",
    },
    {
        "name": "FN_AST_ParseChunk",
        "signature": "FN_AST_ParseChunk(tokens, group, start_id, parent_id)",
        "description": "Public chunk-parser alias for a single statement, kept as the frozen parser chunk interface.",
        "formula": "LAMBDA(tokens,group,start_id,parent_id,FN_AST_ParseStatement(tokens,group,start_id,parent_id))",
        "test": '=LET(t,FN_Lex_FilterTokens(FN_Lex_SourceTokens({"print(42);"})),g,FN_AST_StatementGroups(t),INDEX(FN_AST_ParseChunk(t,INDEX(g,1,0),1,0),1,3))',
        "expected": "CALL_EXPR",
    },
    {
        "name": "FN_AST_Recover",
        "signature": "FN_AST_Recover(tokens, start_id)",
        "description": "Emits ERROR nodes for malformed input while allowing parser output to remain an AST Schema array.",
        "formula": (
            'LAMBDA(tokens,start_id,IFERROR(LET(clean,FILTER(tokens,INDEX(tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'lex,INDEX(clean,,2),n,IF(COUNTA(lex)=0,0,ROWS(clean)),blank,MAKEARRAY(1,9,LAMBDA(r,c,"")),'
            'IF(n=0,blank,LET(last,INDEX(lex,n),last_token,INDEX(clean,n,1),'
            'brace_balance,SUM(--(lex="{"))-SUM(--(lex="}")),paren_balance,SUM(--(lex="("))-SUM(--(lex=")")),'
            'brace_depth,SCAN(0,lex,LAMBDA(depth,t,depth+(t="{")-(t="}"))),'
            'missing_semicolon,IF(AND(last<>";",last<>"}"),HSTACK(start_id,1,"ERROR",last_token,1,0,0,0,"ERR_MISSING_SEMICOLON;recovery=insert_semicolon"),blank),'
            'bad_brace,IF(brace_balance<>0,HSTACK(start_id+1,1,"ERROR",last_token,1,0,0,0,"ERR_UNBALANCED_BRACE;recovery=balance_braces"),blank),'
            'bad_paren,IF(paren_balance<>0,HSTACK(start_id+2,1,"ERROR",last_token,1,0,0,0,"ERR_MISSING_PARENTHESES;recovery=balance_parentheses"),blank),'
            'early_close,IF(MIN(brace_depth)<0,HSTACK(start_id+3,1,"ERROR",last_token,1,0,0,0,"ERR_UNEXPECTED_CLOSE_BRACE;recovery=delete_or_insert_open_brace"),blank),'
            'rows,VSTACK(missing_semicolon,bad_brace,bad_paren,early_close),FILTER(rows,INDEX(rows,,3)<>"",blank))))),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_AST_Recover(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"x = 1"})),1),1,3)',
        "expected": "ERROR",
    },
    {
        "name": "FN_AST_ParseModule",
        "signature": "FN_AST_ParseModule(tokens)",
        "description": "Top-level module parser that creates a PROGRAM node, parses chunks with REDUCE, and appends recovery nodes.",
        "formula": (
            'LAMBDA(tokens,IFERROR(LET(clean,FILTER(tokens,INDEX(tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'lex,INDEX(clean,,2),token_count,IF(COUNTA(lex)=0,0,ROWS(clean)),'
            'IF(token_count=0,HSTACK(1,0,"PROGRAM",0,0,0,0,0,"empty"),'
            'LET(stmts,FN_AST_ParseStatements(clean,2,1),stmt_count,IFERROR(SUM(--(INDEX(stmts,,3)<>"")),0),'
            'program,HSTACK(1,0,"PROGRAM",INDEX(clean,1,1),token_count,IF(stmt_count>0,2,0),stmt_count,0,"module;parser=iterative"),'
            'base,IF(stmt_count>0,VSTACK(program,stmts),program),'
            'next_id,IFERROR(MAX(FILTER(--INDEX(base,,1),INDEX(base,,1)<>""))+1,2),'
            'errors,FN_AST_Recover(clean,next_id),error_count,IFERROR(SUM(--(INDEX(errors,,3)<>"")),0),'
            'IF(error_count>0,VSTACK(base,errors),base)))),HSTACK(1,0,"PROGRAM",0,0,0,0,0,"parse recovery fallback")))'
        ),
        "test": '=TEXTJOIN("|",TRUE,TAKE(INDEX(FN_AST_ParseModule(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"print(42);"}))),,3),2))',
        "expected": "PROGRAM|CALL_EXPR",
    },
    {
        "name": "FN_AST_Diagnostics",
        "signature": "FN_AST_Diagnostics(ast)",
        "description": "Maps parser ERROR nodes to Diagnostic Schema rows with token-derived line and column references.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(errs,FILTER(ast,INDEX(ast,,3)="ERROR",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'cnt,IF(COUNTA(INDEX(errs,,3))=0,0,ROWS(errs)),'
            'IF(cnt=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),LET(tok,INDEX(errs,,4),code,IFERROR(TEXTBEFORE(INDEX(errs,,9)&";",";"),INDEX(errs,,9)),'
            'line,IFERROR(XLOOKUP(tok,INDEX(LEX_FilteredTokenStream,,1),INDEX(LEX_FilteredTokenStream,,4),0),0),'
            'col,IFERROR(XLOOKUP(tok,INDEX(LEX_FilteredTokenStream,,1),INDEX(LEX_FilteredTokenStream,,5),0),0),'
            'HSTACK(SEQUENCE(cnt),MAKEARRAY(cnt,1,LAMBDA(r,c,"Error")),code,line,col,"Parser recovery: "&INDEX(errs,,9),MAKEARRAY(cnt,1,LAMBDA(r,c,"Parser")),MAKEARRAY(cnt,1,LAMBDA(r,c,0)),MAKEARRAY(cnt,1,LAMBDA(r,c,0.85)))))),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_AST_Diagnostics(FN_AST_ParseModule(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"x = 1"})))),1,3)',
        "expected": "ERR_MISSING_SEMICOLON",
    },
    {
        "name": "FN_AST_Visualize",
        "signature": "FN_AST_Visualize(ast)",
        "description": "Formats AST rows as indented ASCII text for visual inspection.",
        "formula": 'LAMBDA(ast,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),ids,INDEX(nodes,,1),types,INDEX(nodes,,3),meta,INDEX(nodes,,9),depths,MAP(ids,LAMBDA(id,FN_Tree_Depth(CHOOSECOLS(nodes,1,2),id))),TEXTJOIN(CHAR(10),TRUE,REPT("  ",depths)&ids&" "&types&IF(meta<>""," ["&meta&"]",""))),""))',
        "test": '=IF(ISNUMBER(SEARCH("PROGRAM",FN_AST_Visualize({1,0,"PROGRAM",1,1,2,1,0,"";2,1,"CALL_EXPR",1,3,0,0,0,""}))),"TRUE","FALSE")',
        "expected": "TRUE",
    },
]

AST_FUNCTION_NAMES = [function["name"] for function in AST_FUNCTIONS]

PHASE6_DEFINED_NAMES = AST_FUNCTION_NAMES + [
    "AST_NodeHeaders",
    "AST_NodeTable",
    "AST_NodeSpillAnchor",
    "AST_DiagnosticHeaders",
    "AST_Diagnostics",
    "AST_DiagnosticSpillAnchor",
    "AST_VisualTree",
    "AST_NodeCount",
    "AST_ErrorNodeCount",
    "DOC_Phase6ASTInterfaces",
    "DOC_Phase6ASTFunctions",
    "DOC_Phase6Gate",
    "DIAG_Phase6ASTTests",
]


def reset_ast_sheet(ws) -> None:
    ws.protection.sheet = False
    ws.delete_rows(1, ws.max_row)
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        ws.column_dimensions[letter].hidden = False
        ws.column_dimensions[letter].width = 13
    ws._tables.clear()
    ws.conditional_formatting._cf_rules.clear()


def style_header_row(ws, start_col: int, end_col: int, row: int = 1) -> None:
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row, col)
        cell.fill = PatternFill("solid", fgColor="111827")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")


def add_named_ast_functions(wb) -> None:
    for function in AST_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_ast_defined_names(wb) -> None:
    sheet = quote_sheetname("AST_Generator")
    names = {
        "AST_NodeHeaders": f"{sheet}!$A$1:$I$1",
        "AST_NodeTable": f"{sheet}!$A$2:$I${AST_INTERFACE_LAST_ROW}",
        "AST_NodeSpillAnchor": f"{sheet}!$A$2",
        "AST_DiagnosticHeaders": f"{sheet}!$K$1:$S$1",
        "AST_Diagnostics": f"{sheet}!$K$2:$S${DIAGNOSTIC_INTERFACE_LAST_ROW}",
        "AST_DiagnosticSpillAnchor": f"{sheet}!$K$2",
        "AST_VisualTree": f"{sheet}!$U$2",
        "AST_NodeCount": f"{sheet}!$AB$2",
        "AST_ErrorNodeCount": f"{sheet}!$AB$3",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def build_ast_generator(wb) -> None:
    ws = wb["AST_Generator"]
    reset_ast_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(AST_HEADERS, start=1):
        ws.cell(1, col, header)
    for col, header in enumerate(DIAGNOSTIC_HEADERS, start=11):
        ws.cell(1, col, header)

    ws["U1"] = "AST Visual Tree"
    ws["AA1"] = "Metric"
    ws["AB1"] = "Value"
    ws["AA2"] = "AST Node Count"
    ws["AB2"] = '=IFERROR(ROWS(FILTER(A2#,(INDEX(A2#,,3)<>""))),0)'
    ws["AA3"] = "Parser Error Node Count"
    ws["AB3"] = '=IFERROR(ROWS(FILTER(A2#,INDEX(A2#,,3)="ERROR")),0)'
    ws["AA4"] = "Parser Diagnostic Count"
    ws["AB4"] = '=IFERROR(ROWS(FILTER(K2#,(INDEX(K2#,,2)<>""))),0)'

    style_header_row(ws, 1, 9)
    style_header_row(ws, 11, 19)
    style_header_row(ws, 21, 21)
    style_header_row(ws, 27, 28)

    ws["A2"] = "=FN_AST_ParseModule(LEX_FilteredTokenSpillAnchor#)"
    ws["K2"] = "=FN_AST_Diagnostics(A2#)"
    ws["U2"] = "=FN_AST_Visualize(A2#)"

    widths = {
        "A": 12,
        "B": 12,
        "C": 20,
        "D": 18,
        "E": 14,
        "F": 16,
        "G": 16,
        "H": 12,
        "I": 64,
        "J": 4,
        "K": 14,
        "L": 14,
        "M": 28,
        "N": 10,
        "O": 12,
        "P": 54,
        "Q": 16,
        "R": 18,
        "S": 14,
        "T": 4,
        "U": 96,
        "AA": 28,
        "AB": 16,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row in ws.iter_rows(min_row=1, max_row=4, min_col=1, max_col=28):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws["U2"].alignment = Alignment(vertical="top", wrap_text=True)

    error_fill = PatternFill("solid", fgColor="FEE2E2")
    expr_fill = PatternFill("solid", fgColor="EFF6FF")
    diagnostic_fill = PatternFill("solid", fgColor="FEF2F2")
    ws.conditional_formatting.add(
        AST_NODE_RANGE,
        FormulaRule(formula=['=$C2="ERROR"'], fill=error_fill),
    )
    ws.conditional_formatting.add(
        AST_NODE_RANGE,
        FormulaRule(formula=['=$C2="BINARY_EXPR"'], fill=expr_fill),
    )
    ws.conditional_formatting.add(
        AST_DIAGNOSTIC_RANGE,
        FormulaRule(formula=['=$L2="Error"'], fill=diagnostic_fill),
    )

    add_named_ast_functions(wb)
    add_ast_defined_names(wb)
    protect_pipeline_sheet(ws)


def append_phase6_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 6 AST Parser Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate parser chunking, precedence, scope, and recovery helpers.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(AST_FUNCTIONS, start=1):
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

    end_row = header_row + len(AST_FUNCTIONS)
    add_table(ws, "DIAG_Phase6ASTTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase6ASTTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 30, "B": 56, "C": 46, "D": 14, "E": 110}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 36
    protect_pipeline_sheet(ws)


def append_phase6_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 6 AST Parser Interfaces")

    interface_rows = [
        ("AST_NodeHeaders", "AST_Generator", "A1:I1", "AST Schema headers for parser output."),
        ("AST_NodeTable", "AST_Generator", AST_NODE_RANGE, "Frozen AST adjacency-list output interface populated from A2 spill."),
        ("AST_NodeSpillAnchor", "AST_Generator", "A2", "Master parser formula anchor consuming LEX_FilteredTokenSpillAnchor#."),
        ("AST_DiagnosticHeaders", "AST_Generator", "K1:S1", "Diagnostic Schema headers for parser recovery diagnostics."),
        ("AST_Diagnostics", "AST_Generator", AST_DIAGNOSTIC_RANGE, "Frozen parser diagnostics output interface."),
        ("AST_DiagnosticSpillAnchor", "AST_Generator", "K2", "Parser diagnostic formula anchor from AST ERROR nodes."),
        ("AST_VisualTree", "AST_Generator", "U2", "ASCII visualization of AST parent/child depth."),
        ("AST_NodeCount", "AST_Generator", "AB2", "Formula-driven AST node count metric."),
        ("AST_ErrorNodeCount", "AST_Generator", "AB3", "Formula-driven parser ERROR node count metric."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase6ASTInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase6ASTInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 6 AST Parser Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in AST_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase6ASTFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase6ASTFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 6 Gate Conditions")
    gates = [
        ("Parser produces AST matching AST Schema", "PASS", "A1:I1 uses the Phase 1 AST Schema headers; A2 spills AST Schema rows."),
        ("Precedence climbing works correctly", "PENDING RECALC", "FN_AST_ParseExpression sorts operators through GRAM_Precedence; the a + b * c test expects + before *."),
        ("Scope management works correctly", "PENDING RECALC", "FN_AST_TokenScopeIDs uses SCAN over braces and the scope test covers block entry."),
        ("Parse recovery handles malformed input", "PENDING RECALC", "FN_AST_Recover emits ERROR nodes for missing semicolons, braces, parentheses, and unexpected close braces."),
        ("No recursion used", "PASS", "Chunk parsing uses REDUCE and scope/recovery scans use SCAN; verifier checks the named-function graph for cycles."),
        ("Regression tests: All previously parsed programs still parse correctly", "PENDING RECALC", "Formula tests reuse Phase 5 lexer outputs as parser inputs."),
        ("Interface freeze: AST output interface frozen", "PASS", f"AST_NodeTable points to {AST_NODE_RANGE}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase6Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase6Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 46, "B": 30, "C": 78, "D": 82}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase5_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 6 Workbook"
    wb.properties.subject = "Formula-driven AST generator and parser"

    build_ast_generator(wb)
    append_phase6_diagnostics(wb)
    append_phase6_documentation(wb)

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
    return destination_for_name(wb, name) == (sheet_name, expected_ref)


def defined_lambda_exists(wb, name: str) -> bool:
    defined_name = wb.defined_names.get(name)
    if defined_name is None:
        return False
    attr_text = defined_name.attr_text or ""
    return attr_text.startswith("LAMBDA(")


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


def formula_contains_direct_self_reference(wb, name: str) -> bool:
    attr_text = wb.defined_names[name].attr_text or ""
    body = attr_text.removeprefix("LAMBDA(")
    return name in body


def function_dependency_graph(wb, names: list[str]) -> dict[str, set[str]]:
    graph = {}
    for name in names:
        attr_text = wb.defined_names[name].attr_text or ""
        graph[name] = {
            candidate
            for candidate in names
            if candidate != name and candidate in attr_text
        }
    return graph


def graph_has_cycle(graph: dict[str, set[str]]) -> bool:
    visiting: set[str] = set()
    visited: set[str] = set()

    def visit(node: str) -> bool:
        if node in visiting:
            return True
        if node in visited:
            return False
        visiting.add(node)
        for dependency in graph.get(node, set()):
            if visit(dependency):
                return True
        visiting.remove(node)
        visited.add(node)
        return False

    return any(visit(node) for node in graph)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    ast = wb["AST_Generator"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase5_checks = verify_phase5_workbook(path)
    ast_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in AST_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, AST_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase6ASTTests")
        if "DIAG_Phase6ASTTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase6ASTInterfaces")
        if "DOC_Phase6ASTInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase6ASTFunctions")
        if "DOC_Phase6ASTFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    conditional_rule_count = sum(
        len(rules)
        for rules in ast.conditional_formatting._cf_rules.values()
    )

    expected_interface_names = {
        "AST_NodeHeaders",
        "AST_NodeTable",
        "AST_NodeSpillAnchor",
        "AST_DiagnosticHeaders",
        "AST_Diagnostics",
        "AST_DiagnosticSpillAnchor",
        "AST_VisualTree",
        "AST_NodeCount",
        "AST_ErrorNodeCount",
    }

    checks = {
        "path": str(path),
        "phase5_regression_pass": bool(phase5_checks.get("phase5_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "ast_sheet_protected": bool(ast.protection.sheet),
        "ast_headers": [ast.cell(1, col).value for col in range(1, 10)] == AST_HEADERS,
        "diagnostic_headers": [ast.cell(1, col).value for col in range(11, 20)] == DIAGNOSTIC_HEADERS,
        "ast_formula": ast["A2"].value == "=FN_AST_ParseModule(LEX_FilteredTokenSpillAnchor#)",
        "parser_diagnostic_formula": ast["K2"].value == "=FN_AST_Diagnostics(A2#)",
        "visualizer_formula": ast["U2"].value == "=FN_AST_Visualize(A2#)",
        "ast_metrics_present": ast["AB2"].value is not None and ast["AB3"].value is not None,
        "ast_functions_defined": all(defined_lambda_exists(wb, name) for name in AST_FUNCTION_NAMES),
        "ast_function_count": len(AST_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in AST_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "chunked_parser_uses_reduce": "REDUCE" in ast_functions.get("FN_AST_ParseStatements", ""),
        "scope_uses_scan": "SCAN" in ast_functions.get("FN_AST_TokenScopeIDs", ""),
        "statement_grouping_uses_scan": "SCAN" in ast_functions.get("FN_AST_StatementGroups", ""),
        "precedence_climbing_uses_grammar": all(
            text in ast_functions.get("FN_AST_ParseExpression", "")
            for text in ["GRAM_Precedence", "SORTBY", "precedence"]
        ),
        "parse_recovery_error_nodes": all(
            code in ast_functions.get("FN_AST_Recover", "")
            for code in [
                "ERR_MISSING_SEMICOLON",
                "ERR_UNBALANCED_BRACE",
                "ERR_MISSING_PARENTHESES",
            ]
        ),
        "synthetic_program_node": '"PROGRAM"' in ast_functions.get("FN_AST_ParseModule", ""),
        "phase6_defined_names_present": all(name in wb.defined_names for name in PHASE6_DEFINED_NAMES),
        "phase6_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "ast_interface_frozen": defined_name_matches(
            wb,
            "AST_NodeTable",
            "AST_Generator",
            f"$A$2:$I${AST_INTERFACE_LAST_ROW}",
        ),
        "diagnostic_interface_frozen": defined_name_matches(
            wb,
            "AST_Diagnostics",
            "AST_Generator",
            f"$K$2:$S${DIAGNOSTIC_INTERFACE_LAST_ROW}",
        ),
        "conditional_formatting_rules": conditional_rule_count >= 3,
        "documentation_phase6_interfaces": "DOC_Phase6ASTInterfaces" in docs.tables,
        "documentation_phase6_functions": "DOC_Phase6ASTFunctions" in docs.tables,
        "documentation_phase6_gate": "DOC_Phase6Gate" in docs.tables,
        "documented_interfaces": expected_interface_names.issubset(documented_interfaces),
        "documented_functions": set(AST_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase6_tests": "DIAG_Phase6ASTTests" in diagnostics.tables,
        "one_test_per_ast_function": set(AST_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(AST_FUNCTION_NAMES),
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
    checks["phase6_pass"] = all(
        [
            checks["phase5_regression_pass"],
            checks["sheets_match"],
            checks["ast_sheet_protected"],
            checks["ast_headers"],
            checks["diagnostic_headers"],
            checks["ast_formula"],
            checks["parser_diagnostic_formula"],
            checks["visualizer_formula"],
            checks["ast_metrics_present"],
            checks["ast_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["chunked_parser_uses_reduce"],
            checks["scope_uses_scan"],
            checks["statement_grouping_uses_scan"],
            checks["precedence_climbing_uses_grammar"],
            checks["parse_recovery_error_nodes"],
            checks["synthetic_program_node"],
            checks["phase6_defined_names_present"],
            checks["phase6_names_resolve"],
            checks["ast_interface_frozen"],
            checks["diagnostic_interface_frozen"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase6_interfaces"],
            checks["documentation_phase6_functions"],
            checks["documentation_phase6_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase6_tests"],
            checks["one_test_per_ast_function"],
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
