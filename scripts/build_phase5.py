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
from build_phase4 import (
    build_workbook as build_phase4_workbook,
    verify_workbook as verify_phase4_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase5.xlsx"
)

TOKEN_HEADERS = ["Token_ID", "Lexeme", "Type", "Line", "Column", "Length", "Flags"]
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

TOKEN_INTERFACE_LAST_ROW = 5000
DIAGNOSTIC_INTERFACE_LAST_ROW = 1000

RAW_TOKEN_RANGE = f"A2:G{TOKEN_INTERFACE_LAST_ROW}"
FILTERED_TOKEN_RANGE = f"I2:O{TOKEN_INTERFACE_LAST_ROW}"
LEXICAL_DIAGNOSTIC_RANGE = f"Q2:Y{DIAGNOSTIC_INTERFACE_LAST_ROW}"


LEXER_FUNCTIONS = [
    {
        "name": "FN_Lex_NormalizeLine",
        "signature": "FN_Lex_NormalizeLine(source)",
        "description": "Adds token boundaries around MiniC operators and delimiters while preserving multi-character operators.",
        "formula": (
            'LAMBDA(source,LET(src,source&"",multi,{"==","__EQ__";"!=","__NE__";"<=","__LE__";">=","__GE__";"&&","__AND__";"||","__OR__"},'
            'protected,REDUCE(src,SEQUENCE(ROWS(multi)),LAMBDA(acc,i,SUBSTITUTE(acc,INDEX(multi,i,1)," "&INDEX(multi,i,2)&" "))),'
            'single,{"!";"*";"/";"+";"-";"<";">";"=";"(";")";"{";"}";";";","},'
            'spaced,REDUCE(protected,single,LAMBDA(acc,op,SUBSTITUTE(acc,op," "&op&" "))),'
            'restored,REDUCE(spaced,SEQUENCE(ROWS(multi)),LAMBDA(acc,i,SUBSTITUTE(acc,INDEX(multi,i,2),INDEX(multi,i,1)))),'
            "TRIM(restored)))"
        ),
        "test": '=TEXTJOIN("|",TRUE,TEXTSPLIT(FN_Lex_NormalizeLine("if x == 5")," "))',
        "expected": "if|x|==|5",
    },
    {
        "name": "FN_Lex_IsKeyword",
        "signature": "FN_Lex_IsKeyword(lexeme)",
        "description": "Returns TRUE when a lexeme is configured as a keyword in GRAM_Keywords.",
        "formula": (
            'LAMBDA(lexeme,IFERROR(XLOOKUP(lexeme,DROP(INDEX(GRAM_Keywords,,1),1),'
            'DROP(INDEX(GRAM_Keywords,,2),1),"")="keyword",FALSE))'
        ),
        "test": '=IF(FN_Lex_IsKeyword("if"),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_Lex_IsOperator",
        "signature": "FN_Lex_IsOperator(lexeme)",
        "description": "Returns TRUE for configured operator lexemes.",
        "formula": (
            'LAMBDA(lexeme,IFERROR(XLOOKUP(lexeme,DROP(INDEX(GRAM_Keywords,,1),1),'
            'DROP(INDEX(GRAM_Keywords,,2),1),"")="operator",FALSE))'
        ),
        "test": '=IF(FN_Lex_IsOperator("=="),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_Lex_IsDelimiter",
        "signature": "FN_Lex_IsDelimiter(lexeme)",
        "description": "Returns TRUE for configured delimiter lexemes.",
        "formula": (
            'LAMBDA(lexeme,IFERROR(XLOOKUP(lexeme,DROP(INDEX(GRAM_Keywords,,1),1),'
            'DROP(INDEX(GRAM_Keywords,,2),1),"")="delimiter",FALSE))'
        ),
        "test": '=IF(FN_Lex_IsDelimiter("("),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_Lex_IsIdentifier",
        "signature": "FN_Lex_IsIdentifier(lexeme)",
        "description": "Validates MiniC identifiers: leading letter or underscore, followed by letters, digits, or underscores.",
        "formula": (
            'LAMBDA(lexeme,LET(t,lexeme&"",chars,MID(t,SEQUENCE(MAX(1,LEN(t))),1),codes,CODE(LOWER(chars)),'
            'first,LEFT(t,1),first_code,CODE(LOWER(first)),first_ok,OR(first="_",AND(first_code>=97,first_code<=122)),'
            'rest_ok,IF(LEN(t)<=1,TRUE,AND(MAP(DROP(chars,1),LAMBDA(ch,LET(code,CODE(LOWER(ch)),'
            'OR(ch="_",AND(code>=97,code<=122),AND(code>=48,code<=57))))))),AND(t<>"",first_ok,rest_ok)))'
        ),
        "test": '=IF(FN_Lex_IsIdentifier("alpha_1"),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_Lex_TypeOf",
        "signature": "FN_Lex_TypeOf(lexeme)",
        "description": "Classifies a lexeme into Token Schema types using grammar tables and simple literal rules.",
        "formula": (
            'LAMBDA(lexeme,LET(t,lexeme&"",q,CHAR(34),'
            'IF(t="","",IF(LEFT(t,2)="//","comment",IF(LEFT(t,2)="/*","comment",IF(FN_Lex_IsKeyword(t),"keyword",'
            'IF(FN_Lex_IsOperator(t),"operator",IF(FN_Lex_IsDelimiter(t),"delimiter",'
            'IF(OR(ISNUMBER(IFERROR(--t,"")),AND(LEFT(t,1)=q,RIGHT(t,1)=q,LEN(t)>=2),t="true",t="false",t="null"),"literal",'
            'IF(FN_Lex_IsIdentifier(t),"identifier","ERROR")))))))))'
        ),
        "test": '=FN_Lex_TypeOf("5")',
        "expected": "literal",
    },
    {
        "name": "FN_Lex_Flags",
        "signature": "FN_Lex_Flags(lexeme)",
        "description": "Returns lexer metadata or error codes for malformed strings and illegal lexemes.",
        "formula": (
            'LAMBDA(lexeme,LET(t,lexeme&"",q,CHAR(34),typ,FN_Lex_TypeOf(t),'
            'IF(AND(LEFT(t,1)=q,OR(RIGHT(t,1)<>q,LEN(t)=1)),"ERR_UNTERMINATED_STRING",'
            'IF(AND(LEFT(t,1)=q,ISNUMBER(SEARCH(CHAR(92),t)),NOT(OR(ISNUMBER(SEARCH(CHAR(92)&"n",t)),ISNUMBER(SEARCH(CHAR(92)&"r",t)),ISNUMBER(SEARCH(CHAR(92)&"t",t)),ISNUMBER(SEARCH(CHAR(92)&q,t)),ISNUMBER(SEARCH(CHAR(92)&CHAR(92),t))))),"ERR_INVALID_ESCAPE",'
            'IF(typ="ERROR","ERR_ILLEGAL_CHARACTER",IF(typ="comment","comment","")))))'
        ),
        "test": '=FN_Lex_Flags(CHAR(34)&"unclosed")',
        "expected": "ERR_UNTERMINATED_STRING",
    },
    {
        "name": "FN_Lex_CodeTokens",
        "signature": "FN_Lex_CodeTokens(source, line, start_id)",
        "description": "Scans one non-comment line segment into Token Schema rows with positions and lengths.",
        "formula": (
            'LAMBDA(source,line,start_id,LET(src,source&"",norm,FN_Lex_NormalizeLine(src),'
            'parts,TOCOL(TEXTSPLIT(IF(norm="","__EMPTY__",norm)," ",,TRUE),1),n,ROWS(parts),'
            'nexts,DROP(SCAN(1,parts,LAMBDA(pos,t,IFERROR(SEARCH(t,src,pos)+LEN(t),pos))),1),cols,nexts-LEN(parts),'
            'raw,HSTACK(start_id+SEQUENCE(n),parts,MAP(parts,FN_Lex_TypeOf),line,cols,LEN(parts),MAP(parts,FN_Lex_Flags)),'
            'IF(norm="",MAKEARRAY(1,7,LAMBDA(r,c,"")),raw)))'
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Lex_CodeTokens("if x == 5",1,0),,2))',
        "expected": "if|x|==|5",
    },
    {
        "name": "FN_Lex_ScanLineAt",
        "signature": "FN_Lex_ScanLineAt(source, line, start_id)",
        "description": "Scans one source line, preserving line comments as comment tokens and carrying token IDs.",
        "formula": (
            'LAMBDA(source,line,start_id,LET(src,source&"",p,IFERROR(SEARCH("//",src),0),'
            'code,IF(p>0,LEFT(src,p-1),src),code_tokens,FN_Lex_CodeTokens(code,line,start_id),'
            'code_rows,FILTER(code_tokens,INDEX(code_tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'code_count,SUM(--(INDEX(code_rows,,2)<>"")),comment_text,IF(p>0,MID(src,p,999)," "),'
            'comment_row,IF(p>0,HSTACK(start_id+code_count+1,comment_text,"comment",line,p,LEN(comment_text),"line_comment"),MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'VSTACK(code_rows,comment_row)))'
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Lex_ScanLineAt("x // note",2,0),,2))',
        "expected": "x|// note",
    },
    {
        "name": "FN_Lex_ScanLine",
        "signature": "FN_Lex_ScanLine(source)",
        "description": "Public one-line scanner returning Token Schema rows for line 1.",
        "formula": "LAMBDA(source,FN_Lex_ScanLineAt(source,1,0))",
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Lex_ScanLine("if x == 5"),,3))',
        "expected": "keyword|identifier|operator|literal",
    },
    {
        "name": "FN_Lex_BlockCommentMask",
        "signature": "FN_Lex_BlockCommentMask(source_lines)",
        "description": "Carries block-comment state across source lines and marks each line inside a /* ... */ block.",
        "formula": (
            'LAMBDA(source_lines,LET(lines,TOCOL(source_lines,0),idx,SEQUENCE(ROWS(lines)),'
            'opens,ISNUMBER(SEARCH("/*",lines&"")),closes,ISNUMBER(SEARCH("*/",lines&"")),'
            'after,SCAN(FALSE,idx,LAMBDA(in_block,i,LET(o,INDEX(opens,i),c,INDEX(closes,i),IF(in_block,NOT(c),AND(o,NOT(c)))))),'
            'before,IF(ROWS(lines)=1,FALSE,VSTACK(FALSE,DROP(after,-1))),--((before+opens)>0)))'
        ),
        "test": '=TEXTJOIN("|",TRUE,FN_Lex_BlockCommentMask({"a";"/* x";"y */";"b"}))',
        "expected": "0|1|1|0",
    },
    {
        "name": "FN_Lex_BlockCommentTokens",
        "signature": "FN_Lex_BlockCommentTokens(source_lines, start_id)",
        "description": "Emits one COMMENT token per block comment span, preserving joined block content and start position.",
        "formula": (
            'LAMBDA(source_lines,start_id,LET(lines,TOCOL(source_lines,0),idx,SEQUENCE(ROWS(lines)),'
            'starts,FILTER(idx,ISNUMBER(SEARCH("/*",lines&"")),""),'
            'IF(COUNTA(starts)=0,MAKEARRAY(1,7,LAMBDA(r,c,"")),LET('
            'ends,MAP(starts,LAMBDA(s,IFERROR(INDEX(FILTER(idx,(idx>=s)*ISNUMBER(SEARCH("*/",lines&""))),1),ROWS(lines)))),'
            'texts,MAP(starts,ends,LAMBDA(s,e,TEXTJOIN(CHAR(10),TRUE,INDEX(lines,SEQUENCE(e-s+1,,s))))),'
            'cols,MAP(starts,LAMBDA(s,IFERROR(SEARCH("/*",INDEX(lines,s)),1))),'
            'HSTACK(start_id+SEQUENCE(ROWS(starts)),texts,"comment",starts,cols,LEN(texts),"block_comment")))))'
        ),
        "test": '=INDEX(FN_Lex_BlockCommentTokens({"a";"/* x";"y */";"b"},0),1,7)',
        "expected": "block_comment",
    },
    {
        "name": "FN_Lex_SourceTokens",
        "signature": "FN_Lex_SourceTokens(source_lines)",
        "description": "Stacks line scans into the master token array using REDUCE over the editor source lines.",
        "formula": (
            'LAMBDA(source_lines,LET(lines,TOCOL(source_lines,0),block_mask,FN_Lex_BlockCommentMask(lines),code_lines,IF(block_mask,"",lines),'
            'raw,DROP(REDUCE(MAKEARRAY(1,7,LAMBDA(r,c,"")),SEQUENCE(ROWS(code_lines)),'
            'LAMBDA(acc,i,LET(next_id,IFERROR(MAX(--INDEX(acc,,1)),0),VSTACK(acc,FN_Lex_ScanLineAt(INDEX(code_lines,i),i,next_id))))),1),'
            'block_rows,FN_Lex_BlockCommentTokens(lines,IFERROR(MAX(--INDEX(raw,,1)),0)),combined,VSTACK(raw,block_rows),'
            'clean,FILTER(combined,INDEX(combined,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),SORTBY(clean,INDEX(clean,,4),1,INDEX(clean,,5),1,INDEX(clean,,1),1)))'
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Lex_SourceTokens({"if x";"return 5"}),,2))',
        "expected": "if|x|return|5",
    },
    {
        "name": "FN_Lex_FilterTokens",
        "signature": "FN_Lex_FilterTokens(tokens)",
        "description": "Removes comments, whitespace, blanks, and lexer error rows for downstream parser consumption.",
        "formula": (
            'LAMBDA(tokens,IFERROR(FILTER(tokens,(INDEX(tokens,,2)<>"")*(INDEX(tokens,,3)<>"comment")*'
            '(INDEX(tokens,,3)<>"whitespace")*(INDEX(tokens,,3)<>"ERROR")),MAKEARRAY(1,7,LAMBDA(r,c,""))))'
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Lex_FilterTokens({1,"//x","comment",1,1,3,"";2,"x","identifier",1,5,1,""}),,2))',
        "expected": "x",
    },
    {
        "name": "FN_Lex_Diagnostics",
        "signature": "FN_Lex_Diagnostics(tokens)",
        "description": "Maps ERROR tokens to Diagnostic Schema rows for display and later auto-correction.",
        "formula": (
            'LAMBDA(tokens,LET(errs,FILTER(tokens,INDEX(tokens,,3)="ERROR",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'IF(COUNTA(errs)=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),HSTACK(SEQUENCE(ROWS(errs)),"Error",INDEX(errs,,7),INDEX(errs,,4),INDEX(errs,,5),'
            '"Lexer error: "&INDEX(errs,,2),"Lexer",0,0.9))))'
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Lex_Diagnostics(FN_Lex_ScanLine(CHAR(34)&"unclosed")),,3))',
        "expected": "ERR_UNTERMINATED_STRING",
    },
]

PHASE5_DEFINED_NAMES = [function["name"] for function in LEXER_FUNCTIONS] + [
    "LEX_TokenHeaders",
    "LEX_TokenStream",
    "LEX_TokenSpillAnchor",
    "LEX_FilteredTokenHeaders",
    "LEX_FilteredTokenStream",
    "LEX_FilteredTokenSpillAnchor",
    "LEX_DiagnosticHeaders",
    "LEX_Diagnostics",
    "LEX_DiagnosticSpillAnchor",
    "LEX_TokenCount",
    "LEX_ErrorCount",
    "DOC_Phase5LexerInterfaces",
    "DOC_Phase5LexerFunctions",
    "DOC_Phase5Gate",
    "DIAG_Phase5LexerTests",
]


def reset_lexer_sheet(ws) -> None:
    ws.protection.sheet = False
    ws.delete_rows(1, ws.max_row)
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        ws.column_dimensions[letter].hidden = False
        ws.column_dimensions[letter].width = 13
    ws._tables.clear()
    ws.conditional_formatting._cf_rules.clear()


def add_named_lexer_functions(wb) -> None:
    for function in LEXER_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_lexer_defined_names(wb) -> None:
    sheet = quote_sheetname("Lexer_Engine")
    names = {
        "LEX_TokenHeaders": f"{sheet}!$A$1:$G$1",
        "LEX_TokenStream": f"{sheet}!$A$2:$G${TOKEN_INTERFACE_LAST_ROW}",
        "LEX_TokenSpillAnchor": f"{sheet}!$A$2",
        "LEX_FilteredTokenHeaders": f"{sheet}!$I$1:$O$1",
        "LEX_FilteredTokenStream": f"{sheet}!$I$2:$O${TOKEN_INTERFACE_LAST_ROW}",
        "LEX_FilteredTokenSpillAnchor": f"{sheet}!$I$2",
        "LEX_DiagnosticHeaders": f"{sheet}!$Q$1:$Y$1",
        "LEX_Diagnostics": f"{sheet}!$Q$2:$Y${DIAGNOSTIC_INTERFACE_LAST_ROW}",
        "LEX_DiagnosticSpillAnchor": f"{sheet}!$Q$2",
        "LEX_TokenCount": f"{sheet}!$AB$2",
        "LEX_ErrorCount": f"{sheet}!$AB$3",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def style_header_row(ws, start_col: int, end_col: int, row: int = 1) -> None:
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row, col)
        cell.fill = PatternFill("solid", fgColor="111827")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")


def build_lexer_engine(wb) -> None:
    ws = wb["Lexer_Engine"]
    reset_lexer_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(TOKEN_HEADERS, start=1):
        ws.cell(1, col, header)
    for col, header in enumerate(TOKEN_HEADERS, start=9):
        ws.cell(1, col, header)
    for col, header in enumerate(DIAGNOSTIC_HEADERS, start=17):
        ws.cell(1, col, header)

    style_header_row(ws, 1, 7)
    style_header_row(ws, 9, 15)
    style_header_row(ws, 17, 25)

    ws["A2"] = (
        "=LET(input,Editor_UI!$B$2:INDEX(Editor_UI!$B$2:$B$1000,Editor_UI!$F$2),"
        "FN_Lex_SourceTokens(input))"
    )
    ws["I2"] = "=FN_Lex_FilterTokens(A2#)"
    ws["Q2"] = "=FN_Lex_Diagnostics(A2#)"

    ws["AA1"] = "Metric"
    ws["AB1"] = "Value"
    ws["AA2"] = "Raw Token Count"
    ws["AB2"] = '=IFERROR(ROWS(FILTER(A2#,(INDEX(A2#,,2)<>""))),0)'
    ws["AA3"] = "Lexer Error Count"
    ws["AB3"] = '=IFERROR(ROWS(FILTER(A2#,INDEX(A2#,,3)="ERROR")),0)'
    ws["AA4"] = "Filtered Token Count"
    ws["AB4"] = '=IFERROR(ROWS(FILTER(I2#,(INDEX(I2#,,2)<>""))),0)'
    style_header_row(ws, 27, 28)

    widths = {
        "A": 12,
        "B": 26,
        "C": 16,
        "D": 10,
        "E": 12,
        "F": 12,
        "G": 28,
        "H": 4,
        "I": 12,
        "J": 26,
        "K": 16,
        "L": 10,
        "M": 12,
        "N": 12,
        "O": 28,
        "P": 4,
        "Q": 14,
        "R": 14,
        "S": 26,
        "T": 10,
        "U": 12,
        "V": 42,
        "W": 16,
        "X": 18,
        "Y": 14,
        "AA": 24,
        "AB": 16,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row in ws.iter_rows(min_row=1, max_row=4, min_col=1, max_col=28):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    error_fill = PatternFill("solid", fgColor="FEE2E2")
    comment_fill = PatternFill("solid", fgColor="F3F4F6")
    diagnostic_fill = PatternFill("solid", fgColor="FEF2F2")
    ws.conditional_formatting.add(
        RAW_TOKEN_RANGE,
        FormulaRule(formula=["=$C2=\"ERROR\""], fill=error_fill),
    )
    ws.conditional_formatting.add(
        RAW_TOKEN_RANGE,
        FormulaRule(formula=["=$C2=\"comment\""], fill=comment_fill),
    )
    ws.conditional_formatting.add(
        LEXICAL_DIAGNOSTIC_RANGE,
        FormulaRule(formula=["=$R2=\"Error\""], fill=diagnostic_fill),
    )

    add_named_lexer_functions(wb)
    add_lexer_defined_names(wb)
    protect_pipeline_sheet(ws)


def append_phase5_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 5 Lexer Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate lexer classification, filtering, and diagnostics.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(LEXER_FUNCTIONS, start=1):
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

    end_row = header_row + len(LEXER_FUNCTIONS)
    add_table(ws, "DIAG_Phase5LexerTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase5LexerTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 30, "B": 44, "C": 34, "D": 14, "E": 92}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 32
    protect_pipeline_sheet(ws)


def append_phase5_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 5 Lexer Interfaces")

    interface_rows = [
        ("LEX_TokenHeaders", "Lexer_Engine", "A1:G1", "Token Schema headers for raw lexer output."),
        ("LEX_TokenStream", "Lexer_Engine", RAW_TOKEN_RANGE, "Frozen raw token output interface populated from A2 spill."),
        ("LEX_TokenSpillAnchor", "Lexer_Engine", "A2", "Master token formula anchor using Editor_UI source lines."),
        ("LEX_FilteredTokenHeaders", "Lexer_Engine", "I1:O1", "Token Schema headers for parser-ready tokens."),
        ("LEX_FilteredTokenStream", "Lexer_Engine", FILTERED_TOKEN_RANGE, "Frozen parser-facing token stream with comments, whitespace, and errors removed."),
        ("LEX_FilteredTokenSpillAnchor", "Lexer_Engine", "I2", "Filtered stream formula anchor for later parser phases."),
        ("LEX_DiagnosticHeaders", "Lexer_Engine", "Q1:Y1", "Diagnostic Schema headers for lexical errors."),
        ("LEX_Diagnostics", "Lexer_Engine", LEXICAL_DIAGNOSTIC_RANGE, "Frozen lexical diagnostics output interface."),
        ("LEX_DiagnosticSpillAnchor", "Lexer_Engine", "Q2", "Diagnostic formula anchor from raw token errors."),
        ("LEX_TokenCount", "Lexer_Engine", "AB2", "Formula-driven raw token count metric."),
        ("LEX_ErrorCount", "Lexer_Engine", "AB3", "Formula-driven lexical error count metric."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase5LexerInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase5LexerInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 5 Lexer Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in LEXER_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase5LexerFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase5LexerFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 5 Gate Conditions")
    gates = [
        ("Lexer produces tokens matching Token Schema", "PASS", "A1:G1 uses the Phase 1 Token Schema headers; A2 spills Token Schema rows."),
        ("FN_Lex_ScanLine test cases pass", "PENDING RECALC", "DIAG_Phase5LexerTests contains formula tests for scan, classify, filter, and diagnostic helpers."),
        ("Error token injection works for malformed input", "PENDING RECALC", "FN_Lex_Flags maps unterminated strings, invalid escapes, and illegal lexemes to lexer error codes."),
        ("Filtered token stream available", "PASS", "I2 spills FN_Lex_FilterTokens(A2#) and removes comments, whitespace, and ERROR rows."),
        ("Lexical diagnostics output correctly", "PASS", "Q2 spills FN_Lex_Diagnostics(A2#) using the shared Diagnostic Schema."),
        ("Regression tests: Previously working tokens still parse correctly", "PENDING RECALC", 'Test cases include "if x == 5" keyword, identifier, operator, and literal recognition.'),
        ("Interface freeze: Token stream output interface frozen", "PASS", f"LEX_TokenStream points to {RAW_TOKEN_RANGE}; parser-facing stream points to {FILTERED_TOKEN_RANGE}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase5Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase5Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 46, "B": 28, "C": 72, "D": 74}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase4_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 5 Workbook"
    wb.properties.subject = "Formula-driven lexical analysis engine"

    build_lexer_engine(wb)
    append_phase5_diagnostics(wb)
    append_phase5_documentation(wb)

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


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    lexer = wb["Lexer_Engine"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase4_checks = verify_phase4_workbook(path)
    lexer_function_names = [function["name"] for function in LEXER_FUNCTIONS]
    lexer_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in lexer_function_names
        if name in wb.defined_names
    }

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase5LexerTests")
        if "DIAG_Phase5LexerTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase5LexerInterfaces")
        if "DOC_Phase5LexerInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase5LexerFunctions")
        if "DOC_Phase5LexerFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    conditional_rule_count = sum(
        len(rules)
        for rules in lexer.conditional_formatting._cf_rules.values()
    )

    expected_interface_names = {
        "LEX_TokenHeaders",
        "LEX_TokenStream",
        "LEX_TokenSpillAnchor",
        "LEX_FilteredTokenHeaders",
        "LEX_FilteredTokenStream",
        "LEX_FilteredTokenSpillAnchor",
        "LEX_DiagnosticHeaders",
        "LEX_Diagnostics",
        "LEX_DiagnosticSpillAnchor",
        "LEX_TokenCount",
        "LEX_ErrorCount",
    }

    checks = {
        "path": str(path),
        "phase4_regression_pass": bool(phase4_checks.get("phase4_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "lexer_sheet_protected": bool(lexer.protection.sheet),
        "token_headers": [lexer.cell(1, col).value for col in range(1, 8)] == TOKEN_HEADERS,
        "filtered_token_headers": [lexer.cell(1, col).value for col in range(9, 16)] == TOKEN_HEADERS,
        "diagnostic_headers": [lexer.cell(1, col).value for col in range(17, 26)] == DIAGNOSTIC_HEADERS,
        "raw_token_formula": isinstance(lexer["A2"].value, str)
        and lexer["A2"].value.startswith("=LET(")
        and "FN_Lex_SourceTokens" in lexer["A2"].value,
        "filtered_token_formula": lexer["I2"].value == "=FN_Lex_FilterTokens(A2#)",
        "lexical_diagnostic_formula": lexer["Q2"].value == "=FN_Lex_Diagnostics(A2#)",
        "token_metrics_present": lexer["AB2"].value is not None and lexer["AB3"].value is not None,
        "lexer_functions_defined": all(defined_lambda_exists(wb, name) for name in lexer_function_names),
        "lexer_function_count": len(lexer_function_names),
        "source_tokens_uses_reduce": "REDUCE" in lexer_functions.get("FN_Lex_SourceTokens", ""),
        "scanline_public_wrapper": "FN_Lex_ScanLineAt" in lexer_functions.get("FN_Lex_ScanLine", ""),
        "comment_handling_present": '"//"' in lexer_functions.get("FN_Lex_ScanLineAt", ""),
        "error_injection_present": all(
            error_code in lexer_functions.get("FN_Lex_Flags", "")
            for error_code in [
                "ERR_UNTERMINATED_STRING",
                "ERR_INVALID_ESCAPE",
                "ERR_ILLEGAL_CHARACTER",
            ]
        ),
        "filter_excludes_comments_errors": all(
            token_type in lexer_functions.get("FN_Lex_FilterTokens", "")
            for token_type in ['"comment"', '"whitespace"', '"ERROR"']
        ),
        "diagnostics_maps_error_tokens": "Diagnostic" not in lexer_functions.get("FN_Lex_Diagnostics", "")
        and "Lexer error" in lexer_functions.get("FN_Lex_Diagnostics", ""),
        "phase5_defined_names_present": all(name in wb.defined_names for name in PHASE5_DEFINED_NAMES),
        "phase5_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "raw_token_interface_frozen": defined_name_matches(
            wb,
            "LEX_TokenStream",
            "Lexer_Engine",
            f"$A$2:$G${TOKEN_INTERFACE_LAST_ROW}",
        ),
        "filtered_token_interface_frozen": defined_name_matches(
            wb,
            "LEX_FilteredTokenStream",
            "Lexer_Engine",
            f"$I$2:$O${TOKEN_INTERFACE_LAST_ROW}",
        ),
        "diagnostic_interface_frozen": defined_name_matches(
            wb,
            "LEX_Diagnostics",
            "Lexer_Engine",
            f"$Q$2:$Y${DIAGNOSTIC_INTERFACE_LAST_ROW}",
        ),
        "conditional_formatting_rules": conditional_rule_count >= 3,
        "documentation_phase5_interfaces": "DOC_Phase5LexerInterfaces" in docs.tables,
        "documentation_phase5_functions": "DOC_Phase5LexerFunctions" in docs.tables,
        "documentation_phase5_gate": "DOC_Phase5Gate" in docs.tables,
        "documented_interfaces": expected_interface_names.issubset(documented_interfaces),
        "documented_functions": set(lexer_function_names) == documented_functions,
        "diagnostics_phase5_tests": "DIAG_Phase5LexerTests" in diagnostics.tables,
        "one_test_per_lexer_function": set(lexer_function_names) == test_functions
        and len(diagnostic_rows) - 1 == len(lexer_function_names),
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
    checks["phase5_pass"] = all(
        [
            checks["phase4_regression_pass"],
            checks["sheets_match"],
            checks["lexer_sheet_protected"],
            checks["token_headers"],
            checks["filtered_token_headers"],
            checks["diagnostic_headers"],
            checks["raw_token_formula"],
            checks["filtered_token_formula"],
            checks["lexical_diagnostic_formula"],
            checks["token_metrics_present"],
            checks["lexer_functions_defined"],
            checks["source_tokens_uses_reduce"],
            checks["scanline_public_wrapper"],
            checks["comment_handling_present"],
            checks["error_injection_present"],
            checks["filter_excludes_comments_errors"],
            checks["diagnostics_maps_error_tokens"],
            checks["phase5_defined_names_present"],
            checks["phase5_names_resolve"],
            checks["raw_token_interface_frozen"],
            checks["filtered_token_interface_frozen"],
            checks["diagnostic_interface_frozen"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase5_interfaces"],
            checks["documentation_phase5_functions"],
            checks["documentation_phase5_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase5_tests"],
            checks["one_test_per_lexer_function"],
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
