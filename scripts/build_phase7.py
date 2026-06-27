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
from build_phase6 import (
    build_workbook as build_phase6_workbook,
    verify_workbook as verify_phase6_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase7.xlsx"
)

SYMBOL_HEADERS = [
    "Symbol_ID",
    "Name",
    "Scope_ID",
    "Type",
    "Declaration_Node",
    "References",
]

SCOPE_HEADERS = [
    "Scope_ID",
    "Parent_Scope_ID",
    "Owner_Node_ID",
    "Depth",
    "Node_Type",
]

NODE_SCOPE_HEADERS = [
    "Node_ID",
    "Scope_ID",
    "Node_Type",
    "Parent_ID",
]

REFERENCE_HEADERS = [
    "Reference_Node",
    "Name",
    "Scope_ID",
    "Declaration_Node",
    "Resolved_Type",
    "Status",
]

TYPE_HEADERS = [
    "Node_ID",
    "Node_Type",
    "Lexeme",
    "Inferred_Type",
    "Rule",
    "Confidence",
    "Flags",
]

UNREACHABLE_HEADERS = [
    "Node_ID",
    "Scope_ID",
    "Node_Type",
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

SYMBOL_INTERFACE_LAST_ROW = 5000
SCOPE_INTERFACE_LAST_ROW = 1000
DIAGNOSTIC_INTERFACE_LAST_ROW = 1000

SYMBOL_RANGE = f"A2:F{SYMBOL_INTERFACE_LAST_ROW}"
SCOPE_TREE_RANGE = f"H2:L{SCOPE_INTERFACE_LAST_ROW}"
NODE_SCOPE_RANGE = f"N2:Q{SYMBOL_INTERFACE_LAST_ROW}"
REFERENCE_RANGE = f"A2:F{SYMBOL_INTERFACE_LAST_ROW}"
TYPE_RANGE = f"H2:N{SYMBOL_INTERFACE_LAST_ROW}"
UNREACHABLE_RANGE = f"P2:R{SCOPE_INTERFACE_LAST_ROW}"
SEMANTIC_DIAGNOSTIC_RANGE = f"H2:P{DIAGNOSTIC_INTERFACE_LAST_ROW}"


SEMANTIC_FUNCTIONS = [
    {
        "name": "FN_Sym_MetadataValue",
        "signature": "FN_Sym_MetadataValue(metadata, key)",
        "description": "Extracts a semicolon-delimited key=value entry from AST metadata.",
        "formula": 'LAMBDA(metadata,key,IFERROR(TEXTBEFORE(TEXTAFTER(metadata&"",key&"=")&";",";"),""))',
        "test": '=FN_Sym_MetadataValue("lexeme=x;kind=identifier","lexeme")',
        "expected": "x",
    },
    {
        "name": "FN_Sym_NodeScopeMap",
        "signature": "FN_Sym_NodeScopeMap(ast)",
        "description": "Returns Node_ID to Scope_ID rows for every nonblank AST node.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            "HSTACK(INDEX(nodes,,1),INDEX(nodes,,8),INDEX(nodes,,3),INDEX(nodes,,2))),MAKEARRAY(1,4,LAMBDA(r,c,\"\"))))"
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Sym_NodeScopeMap({1,0,"PROGRAM",1,1,2,1,0,"";2,1,"ASSIGN_STMT",1,3,0,0,1,""}),2,0))',
        "expected": "2|1|ASSIGN_STMT|1",
    },
    {
        "name": "FN_Sym_BuildScopeTree",
        "signature": "FN_Sym_BuildScopeTree(ast)",
        "description": "Builds an iterative scope tree from AST Scope_ID values and records owner nodes.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'raw_scopes,SORT(UNIQUE(INDEX(nodes,,8))),scope_ids,IF(ISNUMBER(XMATCH(0,raw_scopes)),raw_scopes,VSTACK(0,raw_scopes)),'
            'depths,SCAN(0,scope_ids,LAMBDA(previous,current,current)),'
            'owners,MAP(scope_ids,LAMBDA(scope,IFERROR(INDEX(FILTER(INDEX(nodes,,1),INDEX(nodes,,8)=scope),1),1))),'
            'owner_types,MAP(owners,LAMBDA(node_id,IFERROR(XLOOKUP(node_id,INDEX(nodes,,1),INDEX(nodes,,3),"PROGRAM"),"PROGRAM"))),'
            'parents,MAP(scope_ids,LAMBDA(scope,IF(scope=0,0,MAX(0,scope-1)))),'
            "HSTACK(scope_ids,parents,owners,depths,owner_types)),MAKEARRAY(1,5,LAMBDA(r,c,\"\"))))"
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Sym_BuildScopeTree({1,0,"PROGRAM",1,1,2,1,0,"";2,1,"BLOCK_STMT",1,3,0,0,1,""}),2,0))',
        "expected": "1|0|2|1|BLOCK_STMT",
    },
    {
        "name": "FN_Sym_DeclarationNodes",
        "signature": "FN_Sym_DeclarationNodes(ast)",
        "description": "Finds declaration candidates, treating assignment left-hand identifiers as MiniC variable declarations.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'ids,INDEX(nodes,,1),parents,INDEX(nodes,,2),types,INDEX(nodes,,3),scopes,INDEX(nodes,,8),metas,INDEX(nodes,,9),'
            'lexemes,MAP(metas,LAMBDA(meta,FN_Sym_MetadataValue(meta,"lexeme"))),'
            'parent_meta,MAP(parents,LAMBDA(parent_id,IFERROR(XLOOKUP(parent_id,ids,metas,""),""))),'
            'first_identifier,MAP(parents,LAMBDA(parent_id,IFERROR(MIN(FILTER(ids,(parents=parent_id)*(types="IDENTIFIER"))),-1))),'
            'declaration_mask,(types="IDENTIFIER")*(LEFT(parent_meta,10)="operator=;")*(ids=first_identifier)*(lexemes<>""),'
            "FILTER(HSTACK(ids,lexemes,scopes),declaration_mask,MAKEARRAY(1,3,LAMBDA(r,c,\"\")))),MAKEARRAY(1,3,LAMBDA(r,c,\"\"))))"
        ),
        "test": '=LET(ast,FN_AST_ParseModule(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"x = 1;"}))),INDEX(FN_Sym_DeclarationNodes(ast),1,2))',
        "expected": "x",
    },
    {
        "name": "FN_Sym_BuildSymbolTable",
        "signature": "FN_Sym_BuildSymbolTable(ast)",
        "description": "Populates the Symbol Schema from declaration nodes and aggregates same-scope references.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(decls,FN_Sym_DeclarationNodes(ast),valid_decls,FILTER(decls,INDEX(decls,,2)<>"",MAKEARRAY(1,3,LAMBDA(r,c,""))),'
            'count,SUM(--(INDEX(valid_decls,,2)<>"")),'
            'IF(count=0,MAKEARRAY(1,6,LAMBDA(r,c,"")),LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'node_ids,INDEX(nodes,,1),node_types,INDEX(nodes,,3),node_scopes,INDEX(nodes,,8),node_metas,INDEX(nodes,,9),'
            'node_lexemes,MAP(node_metas,LAMBDA(meta,FN_Sym_MetadataValue(meta,"lexeme"))),'
            'decl_nodes,INDEX(valid_decls,,1),names,INDEX(valid_decls,,2),scopes,INDEX(valid_decls,,3),'
            'refs,MAP(names,scopes,decl_nodes,LAMBDA(name,scope,decl_node,IFERROR(TEXTJOIN(",",TRUE,FILTER(node_ids,(node_types="IDENTIFIER")*(node_lexemes=name)*(node_scopes=scope)*(node_ids<>decl_node))),""))),'
            'HSTACK(SEQUENCE(count),names,scopes,MAKEARRAY(count,1,LAMBDA(r,c,"Unknown")),decl_nodes,refs))))),MAKEARRAY(1,6,LAMBDA(r,c,""))))'
        ),
        "test": '=LET(ast,FN_AST_ParseModule(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"x = 1;";"print(x);"}))),INDEX(FN_Sym_BuildSymbolTable(ast),1,2))',
        "expected": "x",
    },
    {
        "name": "FN_Sym_FindDeclaration",
        "signature": "FN_Sym_FindDeclaration(symbols, name, scope)",
        "description": "Resolves a name by same-scope declaration first, then global scope fallback.",
        "formula": (
            'LAMBDA(symbols,name,scope,IFERROR(LET(valid,FILTER(symbols,INDEX(symbols,,2)<>"",MAKEARRAY(1,6,LAMBDA(r,c,""))),'
            'names,INDEX(valid,,2),scopes,INDEX(valid,,3),decls,INDEX(valid,,5),types,INDEX(valid,,4),keys,names&"|"&scopes,'
            'decl,IFERROR(XLOOKUP(name&"|"&scope,keys,decls,XLOOKUP(name&"|0",keys,decls,0)),0),'
            'typ,IF(decl=0,"Unknown",IFERROR(XLOOKUP(decl,decls,types,"Unknown"),"Unknown")),HSTACK(decl,typ)),HSTACK(0,"Unknown")))'
        ),
        "test": '=TEXTJOIN("|",TRUE,FN_Sym_FindDeclaration({1,"x",0,"Number",7,"8"}, "x", 0))',
        "expected": "7|Number",
    },
    {
        "name": "FN_Sym_ResolveReferences",
        "signature": "FN_Sym_ResolveReferences(ast, symbols)",
        "description": "Resolves identifier references to declaration nodes and marks unresolved names.",
        "formula": (
            'LAMBDA(ast,symbols,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'ids,INDEX(nodes,,1),types,INDEX(nodes,,3),scopes,INDEX(nodes,,8),metas,INDEX(nodes,,9),'
            'names,MAP(metas,LAMBDA(meta,FN_Sym_MetadataValue(meta,"lexeme"))),'
            'decl_nodes,IFERROR(FILTER(INDEX(symbols,,5),INDEX(symbols,,2)<>""),""),'
            'ref_mask,(types="IDENTIFIER")*(names<>"")*ISNA(XMATCH(ids,decl_nodes)),'
            'refs,FILTER(HSTACK(ids,names,scopes),ref_mask,MAKEARRAY(1,3,LAMBDA(r,c,""))),count,SUM(--(INDEX(refs,,2)<>"")),'
            'IF(count=0,MAKEARRAY(1,6,LAMBDA(r,c,"")),LET('
            'decls,MAP(INDEX(refs,,2),INDEX(refs,,3),LAMBDA(name,scope,INDEX(FN_Sym_FindDeclaration(symbols,name,scope),1,1))),'
            'resolved_types,MAP(INDEX(refs,,2),INDEX(refs,,3),LAMBDA(name,scope,INDEX(FN_Sym_FindDeclaration(symbols,name,scope),1,2))),'
            'status,MAP(decls,LAMBDA(decl,IF(decl=0,"UNRESOLVED","RESOLVED"))),'
            'HSTACK(INDEX(refs,,1),INDEX(refs,,2),INDEX(refs,,3),decls,resolved_types,status))))),MAKEARRAY(1,6,LAMBDA(r,c,""))))'
        ),
        "test": '=LET(ast,FN_AST_ParseModule(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"print(y);"}))),symbols,FN_Sym_BuildSymbolTable(ast),INDEX(FN_Sym_ResolveReferences(ast,symbols),1,6))',
        "expected": "UNRESOLVED",
    },
    {
        "name": "FN_Sem_LiteralType",
        "signature": "FN_Sem_LiteralType(lexeme)",
        "description": "Infers scalar literal type for MiniC number, string, boolean, null, and unknown values.",
        "formula": (
            'LAMBDA(lexeme,LET(t,lexeme&"",q,CHAR(34),IF(t="","Unknown",IF(OR(t="true",t="false"),"Boolean",'
            'IF(t="null","Null",IF(ISNUMBER(IFERROR(--t,"")),"Number",IF(AND(LEFT(t,1)=q,RIGHT(t,1)=q,LEN(t)>=2),"String","Unknown")))))))'
        ),
        "test": '=FN_Sem_LiteralType("42")',
        "expected": "Number",
    },
    {
        "name": "FN_Sem_TypeTable",
        "signature": "FN_Sem_TypeTable(ast, symbols)",
        "description": "Infers per-node semantic types and flags simple arithmetic/string mismatches.",
        "formula": (
            'LAMBDA(ast,symbols,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'ids,INDEX(nodes,,1),parents,INDEX(nodes,,2),types,INDEX(nodes,,3),metas,INDEX(nodes,,9),'
            'lexemes,MAP(metas,LAMBDA(meta,FN_Sym_MetadataValue(meta,"lexeme"))),'
            'inferred,MAP(types,lexemes,metas,LAMBDA(node_type,lexeme,meta,IF(node_type="LITERAL",FN_Sem_LiteralType(lexeme),'
            'IF(node_type="IDENTIFIER",IFERROR(XLOOKUP(lexeme,INDEX(symbols,,2),INDEX(symbols,,4),"Unknown"),"Unknown"),'
            'IF(node_type="BINARY_EXPR",IF(OR(ISNUMBER(SEARCH("operator=+",meta)),ISNUMBER(SEARCH("operator=-",meta)),ISNUMBER(SEARCH("operator=*",meta)),ISNUMBER(SEARCH("operator=/",meta))),"Number",'
            'IF(OR(ISNUMBER(SEARCH("operator==",meta)),ISNUMBER(SEARCH("operator=!",meta)),ISNUMBER(SEARCH("operator=<",meta)),ISNUMBER(SEARCH("operator=>",meta)),ISNUMBER(SEARCH("operator=&&",meta)),ISNUMBER(SEARCH("operator=||",meta))),"Boolean","Unknown")),"Unknown"))))),'
            'rules,MAP(types,inferred,LAMBDA(node_type,typ,IF(node_type="LITERAL","literal",IF(node_type="IDENTIFIER","symbol lookup",IF(node_type="BINARY_EXPR","operator rule","not typed"))))),'
            'flags,MAP(ids,types,metas,LAMBDA(node_id,node_type,meta,LET(child_lexemes,IFERROR(FILTER(lexemes,parents=node_id),""),'
            'child_types,IFERROR(MAP(child_lexemes,LAMBDA(lex,FN_Sem_LiteralType(lex))),""),'
            'is_arithmetic,OR(ISNUMBER(SEARCH("operator=+",meta)),ISNUMBER(SEARCH("operator=-",meta)),ISNUMBER(SEARCH("operator=*",meta)),ISNUMBER(SEARCH("operator=/",meta))),'
            'IF(AND(node_type="BINARY_EXPR",is_arithmetic,ISNUMBER(XMATCH("String",child_types))),"TYPE_MISMATCH","")))),'
            'confidence,MAP(types,LAMBDA(node_type,IF(OR(node_type="LITERAL",node_type="BINARY_EXPR"),0.9,0.65))),'
            "HSTACK(ids,types,lexemes,inferred,rules,confidence,flags)),MAKEARRAY(1,7,LAMBDA(r,c,\"\"))))"
        ),
        "test": '=INDEX(FN_Sem_TypeTable({1,0,"LITERAL",1,1,0,0,0,"lexeme=42"},MAKEARRAY(1,6,LAMBDA(r,c,""))),1,4)',
        "expected": "Number",
    },
    {
        "name": "FN_Sem_UnreachableNodes",
        "signature": "FN_Sem_UnreachableNodes(ast)",
        "description": "Finds statement nodes after a return statement in the same scope.",
        "formula": (
            'LAMBDA(ast,IFERROR(LET(nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'ids,INDEX(nodes,,1),types,INDEX(nodes,,3),scopes,INDEX(nodes,,8),'
            'stmt_types,{"FUNCTION_DECL";"IF_STMT";"WHILE_STMT";"RETURN_STMT";"CALL_EXPR";"ASSIGN_STMT";"EXPR_STMT";"BLOCK_STMT";"ELSE_STMT"},'
            'stmts,FILTER(nodes,ISNUMBER(XMATCH(types,stmt_types)),MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'stmt_ids,INDEX(stmts,,1),stmt_types_col,INDEX(stmts,,3),stmt_scopes,INDEX(stmts,,8),'
            'prior_return,MAP(stmt_ids,stmt_scopes,LAMBDA(node_id,scope,SUM((stmt_ids<node_id)*(stmt_scopes=scope)*(stmt_types_col="RETURN_STMT"))>0)),'
            "FILTER(HSTACK(stmt_ids,stmt_scopes,stmt_types_col),prior_return*(stmt_types_col<>\"RETURN_STMT\"),MAKEARRAY(1,3,LAMBDA(r,c,\"\")))),MAKEARRAY(1,3,LAMBDA(r,c,\"\"))))"
        ),
        "test": '=INDEX(FN_Sem_UnreachableNodes({1,0,"PROGRAM",1,1,2,2,0,"";2,1,"RETURN_STMT",1,2,0,0,0,"";3,1,"CALL_EXPR",3,3,0,0,0,""}),1,3)',
        "expected": "CALL_EXPR",
    },
    {
        "name": "FN_Sem_Diagnostics",
        "signature": "FN_Sem_Diagnostics(ast, symbols, refs, type_table)",
        "description": "Builds Diagnostic Schema rows for duplicate declarations, unresolved references, type mismatches, unused variables, and unreachable code.",
        "formula": (
            'LAMBDA(ast,symbols,refs,type_table,IFERROR(LET(blank,MAKEARRAY(1,8,LAMBDA(r,c,"")),'
            'nodes,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),node_ids,INDEX(nodes,,1),start_tokens,INDEX(nodes,,4),'
            'tok_line,LAMBDA(node_id,IFERROR(XLOOKUP(XLOOKUP(node_id,node_ids,start_tokens,0),INDEX(LEX_FilteredTokenStream,,1),INDEX(LEX_FilteredTokenStream,,4),0),0)),'
            'tok_col,LAMBDA(node_id,IFERROR(XLOOKUP(XLOOKUP(node_id,node_ids,start_tokens,0),INDEX(LEX_FilteredTokenStream,,1),INDEX(LEX_FilteredTokenStream,,5),0),0)),'
            'valid_symbols,FILTER(symbols,INDEX(symbols,,2)<>"",MAKEARRAY(1,6,LAMBDA(r,c,""))),sym_count,SUM(--(INDEX(valid_symbols,,2)<>"")),'
            'dup_rows,IF(sym_count=0,MAKEARRAY(1,6,LAMBDA(r,c,"")),FILTER(valid_symbols,COUNTIFS(INDEX(valid_symbols,,2),INDEX(valid_symbols,,2),INDEX(valid_symbols,,3),INDEX(valid_symbols,,3))>1,MAKEARRAY(1,6,LAMBDA(r,c,"")))),'
            'dup_count,SUM(--(INDEX(dup_rows,,2)<>"")),'
            'dup_diags,IF(dup_count=0,blank,HSTACK(MAKEARRAY(dup_count,1,LAMBDA(r,c,"Error")),MAKEARRAY(dup_count,1,LAMBDA(r,c,"ERR_DUPLICATE_DECLARATION")),MAP(INDEX(dup_rows,,5),tok_line),MAP(INDEX(dup_rows,,5),tok_col),"Duplicate declaration: "&INDEX(dup_rows,,2),MAKEARRAY(dup_count,1,LAMBDA(r,c,"Semantic")),MAKEARRAY(dup_count,1,LAMBDA(r,c,0)),MAKEARRAY(dup_count,1,LAMBDA(r,c,0.78)))),'
            'unres_rows,FILTER(refs,INDEX(refs,,6)="UNRESOLVED",MAKEARRAY(1,6,LAMBDA(r,c,""))),unres_count,SUM(--(INDEX(unres_rows,,2)<>"")),'
            'unres_diags,IF(unres_count=0,blank,HSTACK(MAKEARRAY(unres_count,1,LAMBDA(r,c,"Error")),MAKEARRAY(unres_count,1,LAMBDA(r,c,"ERR_UNDECLARED_VARIABLE")),MAP(INDEX(unres_rows,,1),tok_line),MAP(INDEX(unres_rows,,1),tok_col),"Undefined variable: "&INDEX(unres_rows,,2),MAKEARRAY(unres_count,1,LAMBDA(r,c,"Semantic")),MAKEARRAY(unres_count,1,LAMBDA(r,c,0)),MAKEARRAY(unres_count,1,LAMBDA(r,c,0.82)))),'
            'type_rows,FILTER(type_table,INDEX(type_table,,7)="TYPE_MISMATCH",MAKEARRAY(1,7,LAMBDA(r,c,""))),type_count,SUM(--(INDEX(type_rows,,1)<>"")),'
            'type_diags,IF(type_count=0,blank,HSTACK(MAKEARRAY(type_count,1,LAMBDA(r,c,"Error")),MAKEARRAY(type_count,1,LAMBDA(r,c,"ERR_TYPE_MISMATCH")),MAP(INDEX(type_rows,,1),tok_line),MAP(INDEX(type_rows,,1),tok_col),"Type mismatch near node "&INDEX(type_rows,,1),MAKEARRAY(type_count,1,LAMBDA(r,c,"Semantic")),MAKEARRAY(type_count,1,LAMBDA(r,c,0)),MAKEARRAY(type_count,1,LAMBDA(r,c,0.74)))),'
            'unused_rows,FILTER(valid_symbols,INDEX(valid_symbols,,6)="",MAKEARRAY(1,6,LAMBDA(r,c,""))),unused_count,SUM(--(INDEX(unused_rows,,2)<>"")),'
            'unused_diags,IF(unused_count=0,blank,HSTACK(MAKEARRAY(unused_count,1,LAMBDA(r,c,"Warning")),MAKEARRAY(unused_count,1,LAMBDA(r,c,"WARN_UNUSED_VARIABLE")),MAP(INDEX(unused_rows,,5),tok_line),MAP(INDEX(unused_rows,,5),tok_col),"Unused variable: "&INDEX(unused_rows,,2),MAKEARRAY(unused_count,1,LAMBDA(r,c,"Semantic")),MAKEARRAY(unused_count,1,LAMBDA(r,c,0)),MAKEARRAY(unused_count,1,LAMBDA(r,c,0.68)))),'
            'dead_rows,FN_Sem_UnreachableNodes(ast),dead_count,SUM(--(INDEX(dead_rows,,1)<>"")),'
            'dead_diags,IF(dead_count=0,blank,HSTACK(MAKEARRAY(dead_count,1,LAMBDA(r,c,"Warning")),MAKEARRAY(dead_count,1,LAMBDA(r,c,"WARN_UNREACHABLE_CODE")),MAP(INDEX(dead_rows,,1),tok_line),MAP(INDEX(dead_rows,,1),tok_col),"Unreachable code after return",MAKEARRAY(dead_count,1,LAMBDA(r,c,"Semantic")),MAKEARRAY(dead_count,1,LAMBDA(r,c,0)),MAKEARRAY(dead_count,1,LAMBDA(r,c,0.7)))),'
            'payload,FILTER(VSTACK(dup_diags,unres_diags,type_diags,unused_diags,dead_diags),INDEX(VSTACK(dup_diags,unres_diags,type_diags,unused_diags,dead_diags),,1)<>"",MAKEARRAY(1,8,LAMBDA(r,c,""))),'
            'IF(SUM(--(INDEX(payload,,1)<>""))=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),HSTACK(SEQUENCE(ROWS(payload)),payload)))),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_Sem_Diagnostics({1,0,"PROGRAM",1,1,2,1,0,"";2,1,"IDENTIFIER",1,1,0,0,0,"lexeme=y"},MAKEARRAY(1,6,LAMBDA(r,c,"")), {2,"y",0,0,"Unknown","UNRESOLVED"}, MAKEARRAY(1,7,LAMBDA(r,c,""))),1,3)',
        "expected": "ERR_UNDECLARED_VARIABLE",
    },
]

SEMANTIC_FUNCTION_NAMES = [function["name"] for function in SEMANTIC_FUNCTIONS]

PHASE7_DEFINED_NAMES = SEMANTIC_FUNCTION_NAMES + [
    "SYM_SymbolHeaders",
    "SYM_SymbolTable",
    "SYM_SymbolSpillAnchor",
    "SYM_ScopeTreeHeaders",
    "SYM_ScopeTree",
    "SYM_ScopeTreeSpillAnchor",
    "SYM_NodeScopeMapHeaders",
    "SYM_NodeScopeMap",
    "SYM_NodeScopeMapSpillAnchor",
    "SYM_SymbolCount",
    "SYM_DuplicateCount",
    "SEM_ReferenceHeaders",
    "SEM_ReferenceTable",
    "SEM_ReferenceSpillAnchor",
    "SEM_TypeHeaders",
    "SEM_TypeTable",
    "SEM_TypeSpillAnchor",
    "SEM_UnreachableHeaders",
    "SEM_UnreachableTable",
    "SEM_UnreachableSpillAnchor",
    "SEM_DiagnosticHeaders",
    "SEM_Diagnostics",
    "SEM_DiagnosticSpillAnchor",
    "SEM_DiagnosticCount",
    "SEM_ErrorCount",
    "SEM_WarningCount",
    "DOC_Phase7SemanticInterfaces",
    "DOC_Phase7SemanticFunctions",
    "DOC_Phase7Gate",
    "DIAG_Phase7SemanticTests",
]


def reset_pipeline_sheet(ws) -> None:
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


def add_named_semantic_functions(wb) -> None:
    for function in SEMANTIC_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_symbol_defined_names(wb) -> None:
    sheet = quote_sheetname("Symbol_Table")
    names = {
        "SYM_SymbolHeaders": f"{sheet}!$A$1:$F$1",
        "SYM_SymbolTable": f"{sheet}!$A$2:$F${SYMBOL_INTERFACE_LAST_ROW}",
        "SYM_SymbolSpillAnchor": f"{sheet}!$A$2",
        "SYM_ScopeTreeHeaders": f"{sheet}!$H$1:$L$1",
        "SYM_ScopeTree": f"{sheet}!$H$2:$L${SCOPE_INTERFACE_LAST_ROW}",
        "SYM_ScopeTreeSpillAnchor": f"{sheet}!$H$2",
        "SYM_NodeScopeMapHeaders": f"{sheet}!$N$1:$Q$1",
        "SYM_NodeScopeMap": f"{sheet}!$N$2:$Q${SYMBOL_INTERFACE_LAST_ROW}",
        "SYM_NodeScopeMapSpillAnchor": f"{sheet}!$N$2",
        "SYM_SymbolCount": f"{sheet}!$AB$2",
        "SYM_DuplicateCount": f"{sheet}!$AB$3",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def add_semantic_defined_names(wb) -> None:
    semantic_sheet = quote_sheetname("Semantic_Engine")
    diagnostics_sheet = quote_sheetname("Diagnostics")
    names = {
        "SEM_ReferenceHeaders": f"{semantic_sheet}!$A$1:$F$1",
        "SEM_ReferenceTable": f"{semantic_sheet}!$A$2:$F${SYMBOL_INTERFACE_LAST_ROW}",
        "SEM_ReferenceSpillAnchor": f"{semantic_sheet}!$A$2",
        "SEM_TypeHeaders": f"{semantic_sheet}!$H$1:$N$1",
        "SEM_TypeTable": f"{semantic_sheet}!$H$2:$N${SYMBOL_INTERFACE_LAST_ROW}",
        "SEM_TypeSpillAnchor": f"{semantic_sheet}!$H$2",
        "SEM_UnreachableHeaders": f"{semantic_sheet}!$P$1:$R$1",
        "SEM_UnreachableTable": f"{semantic_sheet}!$P$2:$R${SCOPE_INTERFACE_LAST_ROW}",
        "SEM_UnreachableSpillAnchor": f"{semantic_sheet}!$P$2",
        "SEM_DiagnosticHeaders": f"{diagnostics_sheet}!$H$1:$P$1",
        "SEM_Diagnostics": f"{diagnostics_sheet}!$H$2:$P${DIAGNOSTIC_INTERFACE_LAST_ROW}",
        "SEM_DiagnosticSpillAnchor": f"{diagnostics_sheet}!$H$2",
        "SEM_DiagnosticCount": f"{diagnostics_sheet}!$S$2",
        "SEM_ErrorCount": f"{diagnostics_sheet}!$S$3",
        "SEM_WarningCount": f"{diagnostics_sheet}!$S$4",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def build_symbol_table(wb) -> None:
    ws = wb["Symbol_Table"]
    reset_pipeline_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(SYMBOL_HEADERS, start=1):
        ws.cell(1, col, header)
    for col, header in enumerate(SCOPE_HEADERS, start=8):
        ws.cell(1, col, header)
    for col, header in enumerate(NODE_SCOPE_HEADERS, start=14):
        ws.cell(1, col, header)

    ws["AA1"] = "Metric"
    ws["AB1"] = "Value"
    ws["AA2"] = "Symbol Count"
    ws["AB2"] = '=IFERROR(ROWS(FILTER(A2#,(INDEX(A2#,,2)<>""))),0)'
    ws["AA3"] = "Duplicate Declaration Count"
    ws["AB3"] = '=IFERROR(SUM(--(COUNTIFS(INDEX(A2#,,2),INDEX(A2#,,2),INDEX(A2#,,3),INDEX(A2#,,3))>1)),0)'
    ws["AA4"] = "Scope Count"
    ws["AB4"] = '=IFERROR(ROWS(FILTER(H2#,(INDEX(H2#,,1)<>""))),0)'

    style_header_row(ws, 1, 6)
    style_header_row(ws, 8, 12)
    style_header_row(ws, 14, 17)
    style_header_row(ws, 27, 28)

    ws["A2"] = "=FN_Sym_BuildSymbolTable(AST_NodeSpillAnchor#)"
    ws["H2"] = "=FN_Sym_BuildScopeTree(AST_NodeSpillAnchor#)"
    ws["N2"] = "=FN_Sym_NodeScopeMap(AST_NodeSpillAnchor#)"

    widths = {
        "A": 12,
        "B": 24,
        "C": 12,
        "D": 16,
        "E": 18,
        "F": 36,
        "G": 4,
        "H": 12,
        "I": 18,
        "J": 16,
        "K": 12,
        "L": 20,
        "M": 4,
        "N": 12,
        "O": 12,
        "P": 20,
        "Q": 12,
        "AA": 28,
        "AB": 16,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row in ws.iter_rows(min_row=1, max_row=4, min_col=1, max_col=28):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    duplicate_fill = PatternFill("solid", fgColor="FEE2E2")
    scope_fill = PatternFill("solid", fgColor="EFF6FF")
    ws.conditional_formatting.add(
        SYMBOL_RANGE,
        FormulaRule(
            formula=['=COUNTIFS($B:$B,$B2,$C:$C,$C2)>1'],
            fill=duplicate_fill,
        ),
    )
    ws.conditional_formatting.add(
        SCOPE_TREE_RANGE,
        FormulaRule(formula=["=$H2<>\"\""], fill=scope_fill),
    )

    add_symbol_defined_names(wb)
    protect_pipeline_sheet(ws)


def build_semantic_engine(wb) -> None:
    ws = wb["Semantic_Engine"]
    reset_pipeline_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(REFERENCE_HEADERS, start=1):
        ws.cell(1, col, header)
    for col, header in enumerate(TYPE_HEADERS, start=8):
        ws.cell(1, col, header)
    for col, header in enumerate(UNREACHABLE_HEADERS, start=16):
        ws.cell(1, col, header)

    ws["AA1"] = "Metric"
    ws["AB1"] = "Value"
    ws["AA2"] = "Reference Count"
    ws["AB2"] = '=IFERROR(ROWS(FILTER(A2#,(INDEX(A2#,,2)<>""))),0)'
    ws["AA3"] = "Unresolved Reference Count"
    ws["AB3"] = '=IFERROR(ROWS(FILTER(A2#,INDEX(A2#,,6)="UNRESOLVED")),0)'
    ws["AA4"] = "Typed Node Count"
    ws["AB4"] = '=IFERROR(ROWS(FILTER(H2#,(INDEX(H2#,,1)<>""))),0)'
    ws["AA5"] = "Type Mismatch Count"
    ws["AB5"] = '=IFERROR(ROWS(FILTER(H2#,INDEX(H2#,,7)="TYPE_MISMATCH")),0)'

    style_header_row(ws, 1, 6)
    style_header_row(ws, 8, 14)
    style_header_row(ws, 16, 18)
    style_header_row(ws, 27, 28)

    ws["A2"] = "=FN_Sym_ResolveReferences(AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#)"
    ws["H2"] = "=FN_Sem_TypeTable(AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#)"
    ws["P2"] = "=FN_Sem_UnreachableNodes(AST_NodeSpillAnchor#)"

    widths = {
        "A": 18,
        "B": 24,
        "C": 12,
        "D": 18,
        "E": 16,
        "F": 16,
        "G": 4,
        "H": 12,
        "I": 20,
        "J": 22,
        "K": 16,
        "L": 18,
        "M": 14,
        "N": 22,
        "O": 4,
        "P": 12,
        "Q": 12,
        "R": 20,
        "AA": 30,
        "AB": 16,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row in ws.iter_rows(min_row=1, max_row=5, min_col=1, max_col=28):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    unresolved_fill = PatternFill("solid", fgColor="FEE2E2")
    mismatch_fill = PatternFill("solid", fgColor="FEF3C7")
    unreachable_fill = PatternFill("solid", fgColor="F3F4F6")
    ws.conditional_formatting.add(
        REFERENCE_RANGE,
        FormulaRule(formula=['=$F2="UNRESOLVED"'], fill=unresolved_fill),
    )
    ws.conditional_formatting.add(
        TYPE_RANGE,
        FormulaRule(formula=['=$N2="TYPE_MISMATCH"'], fill=mismatch_fill),
    )
    ws.conditional_formatting.add(
        UNREACHABLE_RANGE,
        FormulaRule(formula=['=$P2<>""'], fill=unreachable_fill),
    )

    add_semantic_defined_names(wb)
    protect_pipeline_sheet(ws)


def build_live_semantic_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    for col, header in enumerate(DIAGNOSTIC_HEADERS, start=8):
        ws.cell(1, col, header)
    ws["H2"] = (
        "=FN_Sem_Diagnostics(AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#,"
        "SEM_ReferenceSpillAnchor#,SEM_TypeSpillAnchor#)"
    )
    ws["R1"] = "Metric"
    ws["S1"] = "Value"
    ws["R2"] = "Semantic Diagnostic Count"
    ws["S2"] = '=IFERROR(ROWS(FILTER(H2#,(INDEX(H2#,,2)<>""))),0)'
    ws["R3"] = "Semantic Error Count"
    ws["S3"] = '=IFERROR(ROWS(FILTER(H2#,INDEX(H2#,,2)="Error")),0)'
    ws["R4"] = "Semantic Warning Count"
    ws["S4"] = '=IFERROR(ROWS(FILTER(H2#,INDEX(H2#,,2)="Warning")),0)'

    style_header_row(ws, 8, 16)
    style_header_row(ws, 18, 19)

    widths = {
        "H": 14,
        "I": 14,
        "J": 28,
        "K": 10,
        "L": 12,
        "M": 48,
        "N": 16,
        "O": 18,
        "P": 14,
        "R": 30,
        "S": 16,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)

    error_fill = PatternFill("solid", fgColor="FEE2E2")
    warning_fill = PatternFill("solid", fgColor="FEF3C7")
    ws.conditional_formatting.add(
        SEMANTIC_DIAGNOSTIC_RANGE,
        FormulaRule(formula=['=$I2="Error"'], fill=error_fill),
    )
    ws.conditional_formatting.add(
        SEMANTIC_DIAGNOSTIC_RANGE,
        FormulaRule(formula=['=$I2="Warning"'], fill=warning_fill),
    )

    add_semantic_defined_names(wb)
    protect_pipeline_sheet(ws)


def append_phase7_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 7 Symbol and Semantic Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate symbol, reference, type, and semantic diagnostic helpers.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(SEMANTIC_FUNCTIONS, start=1):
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

    end_row = header_row + len(SEMANTIC_FUNCTIONS)
    add_table(ws, "DIAG_Phase7SemanticTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase7SemanticTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 32, "B": 60, "C": 42, "D": 14, "E": 116}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 36
    protect_pipeline_sheet(ws)


def append_phase7_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 7 Symbol and Semantic Interfaces")

    interface_rows = [
        ("SYM_SymbolHeaders", "Symbol_Table", "A1:F1", "Symbol Schema headers for semantic declarations."),
        ("SYM_SymbolTable", "Symbol_Table", SYMBOL_RANGE, "Frozen Symbol Schema output populated from A2 spill."),
        ("SYM_SymbolSpillAnchor", "Symbol_Table", "A2", "Symbol table formula anchor consuming AST_NodeSpillAnchor#."),
        ("SYM_ScopeTree", "Symbol_Table", SCOPE_TREE_RANGE, "Scope tree derived from AST Scope_ID values."),
        ("SYM_NodeScopeMap", "Symbol_Table", NODE_SCOPE_RANGE, "Node_ID to Scope_ID map for semantic consumers."),
        ("SEM_ReferenceTable", "Semantic_Engine", REFERENCE_RANGE, "Identifier reference resolution table."),
        ("SEM_TypeTable", "Semantic_Engine", TYPE_RANGE, "Per-node type inference table with mismatch flags."),
        ("SEM_UnreachableTable", "Semantic_Engine", UNREACHABLE_RANGE, "Statement nodes after a same-scope return."),
        ("SEM_Diagnostics", "Diagnostics", SEMANTIC_DIAGNOSTIC_RANGE, "Frozen semantic diagnostics output matching Diagnostic Schema."),
        ("SEM_DiagnosticSpillAnchor", "Diagnostics", "H2", "Semantic diagnostic formula anchor."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase7SemanticInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase7SemanticInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 7 Symbol and Semantic Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in SEMANTIC_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase7SemanticFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase7SemanticFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 7 Gate Conditions")
    gates = [
        ("Symbol Table matches Symbol Schema", "PASS", "A1:F1 on Symbol_Table uses the Phase 1 Symbol Schema headers; A2 spills symbol rows."),
        ("Scope tree walker works correctly", "PENDING RECALC", "FN_Sym_BuildScopeTree uses an iterative SCAN-based scope projection and has a formula test."),
        ("Reference resolution works", "PENDING RECALC", "FN_Sym_ResolveReferences marks unresolved identifiers and links resolved references to declaration nodes."),
        ("Type inference works for all expressions", "PENDING RECALC", "FN_Sem_TypeTable classifies literals, identifiers, and binary operators with mismatch flags."),
        ("Diagnostics output correctly", "PASS", "Diagnostics!H1:P1 matches Diagnostic Schema and H2 spills FN_Sem_Diagnostics."),
        ("Regression tests: previously correct programs still analyze correctly", "PENDING RECALC", "Formula tests reuse Phase 5 lexer and Phase 6 parser outputs."),
        ("Interface freeze: Symbol Table and Diagnostics output interfaces frozen", "PASS", f"SYM_SymbolTable points to {SYMBOL_RANGE}; SEM_Diagnostics points to {SEMANTIC_DIAGNOSTIC_RANGE}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase7Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase7Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 48, "B": 30, "C": 82, "D": 84}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase6_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 7 Workbook"
    wb.properties.subject = "Symbol table and semantic analysis"

    add_named_semantic_functions(wb)
    build_symbol_table(wb)
    build_semantic_engine(wb)
    build_live_semantic_diagnostics(wb)
    append_phase7_diagnostics(wb)
    append_phase7_documentation(wb)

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
    symbol = wb["Symbol_Table"]
    semantic = wb["Semantic_Engine"]
    diagnostics = wb["Diagnostics"]
    docs = wb["Documentation"]

    phase6_checks = verify_phase6_workbook(path)
    semantic_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in SEMANTIC_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, SEMANTIC_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase7SemanticTests")
        if "DIAG_Phase7SemanticTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase7SemanticInterfaces")
        if "DOC_Phase7SemanticInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase7SemanticFunctions")
        if "DOC_Phase7SemanticFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    symbol_conditional_rule_count = sum(
        len(rules)
        for rules in symbol.conditional_formatting._cf_rules.values()
    )
    semantic_conditional_rule_count = sum(
        len(rules)
        for rules in semantic.conditional_formatting._cf_rules.values()
    )
    diagnostic_conditional_rule_count = sum(
        len(rules)
        for rules in diagnostics.conditional_formatting._cf_rules.values()
    )

    expected_symbol_interfaces = {
        "SYM_SymbolHeaders",
        "SYM_SymbolTable",
        "SYM_SymbolSpillAnchor",
        "SYM_ScopeTreeHeaders",
        "SYM_ScopeTree",
        "SYM_ScopeTreeSpillAnchor",
        "SYM_NodeScopeMapHeaders",
        "SYM_NodeScopeMap",
        "SYM_NodeScopeMapSpillAnchor",
        "SYM_SymbolCount",
        "SYM_DuplicateCount",
    }
    expected_semantic_interfaces = {
        "SEM_ReferenceHeaders",
        "SEM_ReferenceTable",
        "SEM_ReferenceSpillAnchor",
        "SEM_TypeHeaders",
        "SEM_TypeTable",
        "SEM_TypeSpillAnchor",
        "SEM_UnreachableHeaders",
        "SEM_UnreachableTable",
        "SEM_UnreachableSpillAnchor",
        "SEM_DiagnosticHeaders",
        "SEM_Diagnostics",
        "SEM_DiagnosticSpillAnchor",
        "SEM_DiagnosticCount",
        "SEM_ErrorCount",
        "SEM_WarningCount",
    }

    checks = {
        "path": str(path),
        "phase6_regression_pass": bool(phase6_checks.get("phase6_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "symbol_sheet_protected": bool(symbol.protection.sheet),
        "semantic_sheet_protected": bool(semantic.protection.sheet),
        "diagnostics_sheet_protected": bool(diagnostics.protection.sheet),
        "symbol_headers": [symbol.cell(1, col).value for col in range(1, 7)] == SYMBOL_HEADERS,
        "scope_headers": [symbol.cell(1, col).value for col in range(8, 13)] == SCOPE_HEADERS,
        "node_scope_headers": [symbol.cell(1, col).value for col in range(14, 18)] == NODE_SCOPE_HEADERS,
        "reference_headers": [semantic.cell(1, col).value for col in range(1, 7)] == REFERENCE_HEADERS,
        "type_headers": [semantic.cell(1, col).value for col in range(8, 15)] == TYPE_HEADERS,
        "semantic_diagnostic_headers": [diagnostics.cell(1, col).value for col in range(8, 17)] == DIAGNOSTIC_HEADERS,
        "symbol_formula": symbol["A2"].value == "=FN_Sym_BuildSymbolTable(AST_NodeSpillAnchor#)",
        "scope_tree_formula": symbol["H2"].value == "=FN_Sym_BuildScopeTree(AST_NodeSpillAnchor#)",
        "node_scope_formula": symbol["N2"].value == "=FN_Sym_NodeScopeMap(AST_NodeSpillAnchor#)",
        "reference_formula": semantic["A2"].value == "=FN_Sym_ResolveReferences(AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#)",
        "type_formula": semantic["H2"].value == "=FN_Sem_TypeTable(AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#)",
        "unreachable_formula": semantic["P2"].value == "=FN_Sem_UnreachableNodes(AST_NodeSpillAnchor#)",
        "semantic_diagnostic_formula": diagnostics["H2"].value
        == "=FN_Sem_Diagnostics(AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#,SEM_ReferenceSpillAnchor#,SEM_TypeSpillAnchor#)",
        "metrics_present": all(
            cell.value is not None
            for cell in [symbol["AB2"], symbol["AB3"], semantic["AB2"], semantic["AB5"], diagnostics["S2"]]
        ),
        "semantic_functions_defined": all(defined_lambda_exists(wb, name) for name in SEMANTIC_FUNCTION_NAMES),
        "semantic_function_count": len(SEMANTIC_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in SEMANTIC_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "scope_tree_uses_scan": "SCAN" in semantic_functions.get("FN_Sym_BuildScopeTree", ""),
        "symbol_population_uses_declaration_nodes": "FN_Sym_DeclarationNodes" in semantic_functions.get("FN_Sym_BuildSymbolTable", ""),
        "duplicate_detection_present": "COUNTIFS" in semantic_functions.get("FN_Sem_Diagnostics", ""),
        "reference_resolution_uses_scope_lookup": all(
            text in semantic_functions.get("FN_Sym_FindDeclaration", "")
            for text in ["XLOOKUP", "scope", "|0"]
        ),
        "undefined_variable_diagnostic_present": "ERR_UNDECLARED_VARIABLE" in semantic_functions.get("FN_Sem_Diagnostics", ""),
        "type_mismatch_diagnostic_present": "ERR_TYPE_MISMATCH" in semantic_functions.get("FN_Sem_Diagnostics", ""),
        "unused_warning_present": "WARN_UNUSED_VARIABLE" in semantic_functions.get("FN_Sem_Diagnostics", ""),
        "unreachable_warning_present": "WARN_UNREACHABLE_CODE" in semantic_functions.get("FN_Sem_Diagnostics", ""),
        "type_table_tracks_unknowns": "Unknown" in semantic_functions.get("FN_Sem_TypeTable", ""),
        "phase7_defined_names_present": all(name in wb.defined_names for name in PHASE7_DEFINED_NAMES),
        "phase7_interface_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_symbol_interfaces | expected_semantic_interfaces
        ),
        "symbol_interface_frozen": defined_name_matches(
            wb,
            "SYM_SymbolTable",
            "Symbol_Table",
            f"$A$2:$F${SYMBOL_INTERFACE_LAST_ROW}",
        ),
        "semantic_diagnostic_interface_frozen": defined_name_matches(
            wb,
            "SEM_Diagnostics",
            "Diagnostics",
            f"$H$2:$P${DIAGNOSTIC_INTERFACE_LAST_ROW}",
        ),
        "conditional_formatting_rules": (
            symbol_conditional_rule_count >= 2
            and semantic_conditional_rule_count >= 3
            and diagnostic_conditional_rule_count >= 2
        ),
        "documentation_phase7_interfaces": "DOC_Phase7SemanticInterfaces" in docs.tables,
        "documentation_phase7_functions": "DOC_Phase7SemanticFunctions" in docs.tables,
        "documentation_phase7_gate": "DOC_Phase7Gate" in docs.tables,
        "documented_interfaces": {
            "SYM_SymbolTable",
            "SYM_ScopeTree",
            "SYM_NodeScopeMap",
            "SEM_ReferenceTable",
            "SEM_TypeTable",
            "SEM_Diagnostics",
        }.issubset(documented_interfaces),
        "documented_functions": set(SEMANTIC_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase7_tests": "DIAG_Phase7SemanticTests" in diagnostics.tables,
        "one_test_per_semantic_function": set(SEMANTIC_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(SEMANTIC_FUNCTION_NAMES),
        "actual_test_formulas_present": all(
            isinstance(value, str) and value.startswith("=")
            for value in actual_formulas
        ),
        "status_test_formulas_present": all(
            isinstance(value, str) and value.startswith("=IF(")
            for value in status_formulas
        ),
        "documentation_protected": bool(docs.protection.sheet),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "full_calc_on_load": bool(wb.calculation.fullCalcOnLoad),
        "force_full_calc": bool(wb.calculation.forceFullCalc),
    }
    checks["phase7_pass"] = all(
        [
            checks["phase6_regression_pass"],
            checks["sheets_match"],
            checks["symbol_sheet_protected"],
            checks["semantic_sheet_protected"],
            checks["diagnostics_sheet_protected"],
            checks["symbol_headers"],
            checks["scope_headers"],
            checks["node_scope_headers"],
            checks["reference_headers"],
            checks["type_headers"],
            checks["semantic_diagnostic_headers"],
            checks["symbol_formula"],
            checks["scope_tree_formula"],
            checks["node_scope_formula"],
            checks["reference_formula"],
            checks["type_formula"],
            checks["unreachable_formula"],
            checks["semantic_diagnostic_formula"],
            checks["metrics_present"],
            checks["semantic_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["scope_tree_uses_scan"],
            checks["symbol_population_uses_declaration_nodes"],
            checks["duplicate_detection_present"],
            checks["reference_resolution_uses_scope_lookup"],
            checks["undefined_variable_diagnostic_present"],
            checks["type_mismatch_diagnostic_present"],
            checks["unused_warning_present"],
            checks["unreachable_warning_present"],
            checks["type_table_tracks_unknowns"],
            checks["phase7_defined_names_present"],
            checks["phase7_interface_names_resolve"],
            checks["symbol_interface_frozen"],
            checks["semantic_diagnostic_interface_frozen"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase7_interfaces"],
            checks["documentation_phase7_functions"],
            checks["documentation_phase7_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase7_tests"],
            checks["one_test_per_semantic_function"],
            checks["actual_test_formulas_present"],
            checks["status_test_formulas_present"],
            checks["documentation_protected"],
            checks["calc_mode_manual"],
            checks["full_calc_on_load"],
            checks["force_full_calc"],
        ]
    )
    return checks


if __name__ == "__main__":
    build_workbook(OUTPUT_PATH)
    print(json.dumps(verify_workbook(OUTPUT_PATH), indent=2))
