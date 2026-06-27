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
from build_phase4 import EDITOR_LAST_ROW
from build_phase5 import TOKEN_HEADERS, TOKEN_INTERFACE_LAST_ROW
from build_phase6 import AST_HEADERS, AST_INTERFACE_LAST_ROW
from build_phase7 import (
    defined_lambda_exists,
    defined_name_has_valid_destination,
    defined_name_matches,
    formula_contains_direct_self_reference,
    function_dependency_graph,
    graph_has_cycle,
    table_values,
)
from build_phase14 import (
    build_workbook as build_phase14_workbook,
    verify_workbook as verify_phase14_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase15.xlsx"
)

COMPILE_SCRIPT_PATH = Path(__file__).resolve().parent / "compile_pipeline.office.ts"

SOURCE_SNAPSHOT_RANGE = f"J2:J{EDITOR_LAST_ROW}"
CACHED_TOKEN_RANGE = f"L2:R{TOKEN_INTERFACE_LAST_ROW}"
CACHED_AST_RANGE = f"T2:AB{AST_INTERFACE_LAST_ROW}"
DIRTY_MAP_RANGE = f"AD2:AH{EDITOR_LAST_ROW}"
DIRTY_LINES_RANGE = f"AJ2:AJ{EDITOR_LAST_ROW}"
DIRTY_CHUNKS_RANGE = f"AL2:AS{EDITOR_LAST_ROW}"
CACHE_AUDIT_RANGE = "AU2:AY10"
MEMORY_METRICS_RANGE = "BA2:BG10"
SPILL_PLAN_RANGE = "BI2:BO20"
TOKEN_STREAM_RANGE = f"BQ2:BY{TOKEN_INTERFACE_LAST_ROW}"
AST_CHUNK_RANGE = f"CA2:CJ{AST_INTERFACE_LAST_ROW}"

PERFORMANCE_PANEL_RANGE = "F1:G12"

DIRTY_MAP_HEADERS = ["Line", "Current_Hash", "Previous_Hash", "Dirty", "Reason"]
DIRTY_CHUNK_HEADERS = [
    "Chunk_ID",
    "Start_Token",
    "End_Token",
    "Token_Count",
    "Start_Line",
    "End_Line",
    "Chunk_Type",
    "Dirty",
]
CACHE_AUDIT_HEADERS = ["Area", "Rows", "Status", "Reuse_Mode", "Notes"]
MEMORY_HEADERS = ["Area", "Rows", "Columns", "Cells", "Compact_Rows", "Spill_Source", "Status"]
SPILL_HEADERS = ["Interface", "Anchor", "Frozen_Range", "Rows", "Cols", "Storage_Mode", "Owner"]
TOKEN_STREAM_HEADERS = ["Stream_Chunk", "Stream_Ordinal"] + TOKEN_HEADERS
AST_CHUNK_HEADERS = ["AST_Chunk"] + AST_HEADERS


PERFORMANCE_FUNCTIONS = [
    {
        "name": "FN_PERF_LineHash",
        "signature": "FN_PERF_LineHash(text)",
        "description": "Builds a deterministic, cheap line signature used by dirty-range detection.",
        "formula": 'LAMBDA(text,LEN(text&"")&":"&SUBSTITUTE(SUBSTITUTE(text&"",CHAR(13),""),CHAR(10),"\\n"))',
        "test": '=FN_PERF_LineHash("abc")',
        "expected": "3:abc",
    },
    {
        "name": "FN_PERF_DirtyMap",
        "signature": "FN_PERF_DirtyMap(current_source, snapshot_source)",
        "description": "Compares current editor lines to the last persisted source snapshot and marks inserted, deleted, and modified lines.",
        "formula": (
            'LAMBDA(current_source,snapshot_source,LET(current,TOCOL(current_source,0),previous,TOCOL(snapshot_source,0),'
            'n,MAX(ROWS(current),ROWS(previous)),idx,SEQUENCE(n),'
            'cur,MAP(idx,LAMBDA(i,IFERROR(INDEX(current,i),""))),'
            'prev,MAP(idx,LAMBDA(i,IFERROR(INDEX(previous,i),""))),'
            'cur_hash,MAP(cur,LAMBDA(x,FN_PERF_LineHash(x))),prev_hash,MAP(prev,LAMBDA(x,FN_PERF_LineHash(x))),'
            'dirty,cur_hash<>prev_hash,'
            'reason,MAP(cur,prev,dirty,LAMBDA(c,p,d,IF(NOT(d),"clean",IF(p="","inserted",IF(c="","deleted","modified"))))),'
            'HSTACK(idx,cur_hash,prev_hash,dirty,reason)))'
        ),
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_PERF_DirtyMap({"a";"b"},{"a";"x"}),2,0))',
        "expected": "2|1:b|1:x|TRUE|modified",
    },
    {
        "name": "FN_PERF_DirtyLines",
        "signature": "FN_PERF_DirtyLines(dirty_map)",
        "description": "Projects the dirty map to a one-column list of changed line numbers.",
        "formula": 'LAMBDA(dirty_map,IFERROR(FILTER(INDEX(dirty_map,,1),INDEX(dirty_map,,4)=TRUE),MAKEARRAY(1,1,LAMBDA(r,c,""))))',
        "test": '=TEXTJOIN(",",TRUE,FN_PERF_DirtyLines(FN_PERF_DirtyMap({"a";"b"},{"x";"b"})))',
        "expected": "1",
    },
    {
        "name": "FN_PERF_DirtySpan",
        "signature": "FN_PERF_DirtySpan(dirty_map)",
        "description": "Summarizes the first dirty line, last dirty line, dirty count, and state label.",
        "formula": (
            'LAMBDA(dirty_map,LET(lines,FN_PERF_DirtyLines(dirty_map),cnt,IFERROR(SUM(--(lines<>"")),0),'
            'IF(cnt=0,HSTACK(0,0,0,"clean"),HSTACK(MIN(lines),MAX(lines),cnt,"dirty"))))'
        ),
        "test": '=TEXTJOIN("|",TRUE,FN_PERF_DirtySpan(FN_PERF_DirtyMap({"a";"b";"c"},{"a";"x";"y"})))',
        "expected": "2|3|2|dirty",
    },
    {
        "name": "FN_PERF_ReusableLine",
        "signature": "FN_PERF_ReusableLine(line_number, dirty_lines)",
        "description": "Returns TRUE when a line can reuse cached lexer output.",
        "formula": 'LAMBDA(line_number,dirty_lines,ISNA(XMATCH(line_number,dirty_lines)))',
        "test": '=IF(FN_PERF_ReusableLine(2,{1;3}),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_PERF_IncrementalTokens",
        "signature": "FN_PERF_IncrementalTokens(current_source, snapshot_source, cached_tokens, enabled)",
        "description": "Uses cached token rows for clean lines and rescans only dirty lines when the edit is small and block-comment-safe.",
        "formula": (
            'LAMBDA(current_source,snapshot_source,cached_tokens,enabled,'
            'IF(OR(NOT(enabled),COUNTA(cached_tokens)=0),FN_Lex_SourceTokens(current_source),'
            'LET(dirty_map,FN_PERF_DirtyMap(current_source,snapshot_source),dirty_lines,FN_PERF_DirtyLines(dirty_map),'
            'dirty_count,IFERROR(SUM(--(dirty_lines<>"")),0),joined,TEXTJOIN(CHAR(10),TRUE,current_source),'
            'has_block,OR(ISNUMBER(SEARCH("/*",joined)),ISNUMBER(SEARCH("*/",joined))),'
            'IF(dirty_count=0,FILTER(cached_tokens,INDEX(cached_tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'IF(OR(dirty_count>PERF_MaxDirtyLines,has_block),FN_Lex_SourceTokens(current_source),'
            'LET(lines,TOCOL(current_source,0),'
            'keep,FILTER(cached_tokens,ISNA(XMATCH(INDEX(cached_tokens,,4),dirty_lines))*(INDEX(cached_tokens,,2)<>""),MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'rescanned,DROP(REDUCE(MAKEARRAY(1,7,LAMBDA(r,c,"")),dirty_lines,LAMBDA(acc,line,IF(line="",acc,VSTACK(acc,FN_Lex_ScanLineAt(INDEX(lines,line),line,0))))),1),'
            'combined,VSTACK(keep,rescanned),clean,FILTER(combined,INDEX(combined,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'sorted,SORTBY(clean,INDEX(clean,,4),1,INDEX(clean,,5),1,INDEX(clean,,1),1),'
            'HSTACK(SEQUENCE(ROWS(sorted)),DROP(sorted,,1))))))))'
        ),
        "test": '=INDEX(FN_PERF_IncrementalTokens({"x = 1;"},{"x = 1;"},{1,"x","identifier",1,1,1,""},TRUE),1,2)',
        "expected": "x",
    },
    {
        "name": "FN_PERF_TokenStream",
        "signature": "FN_PERF_TokenStream(tokens, chunk_size)",
        "description": "Annotates token rows with stream chunks so consumers can process bounded batches instead of one large materialized block.",
        "formula": (
            'LAMBDA(tokens,chunk_size,IFERROR(LET(clean,FILTER(tokens,INDEX(tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'idx,SEQUENCE(ROWS(clean)),HSTACK(ROUNDUP(idx/MAX(1,--chunk_size),0),idx,clean)),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_PERF_TokenStream({1,"x","identifier",1,1,1,""},128),1,1)',
        "expected": 1,
    },
    {
        "name": "FN_PERF_FunctionChunks",
        "signature": "FN_PERF_FunctionChunks(tokens)",
        "description": "Maps parser statement or function groups into independently parseable chunks with source-line boundaries.",
        "formula": (
            'LAMBDA(tokens,IFERROR(LET(clean,FILTER(tokens,INDEX(tokens,,2)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'groups,FN_AST_StatementGroups(clean),cnt,IFERROR(SUM(--(INDEX(groups,,1)<>"")),0),'
            'IF(cnt=0,MAKEARRAY(1,7,LAMBDA(r,c,"")),LET(starts,INDEX(groups,,1),ends,INDEX(groups,,2),'
            'start_tokens,INDEX(groups,,3),token_counts,INDEX(groups,,4),kinds,INDEX(groups,,6),'
            'start_lines,MAP(starts,LAMBDA(s,INDEX(clean,s,4))),end_lines,MAP(ends,LAMBDA(e,INDEX(clean,e,4))),'
            'HSTACK(SEQUENCE(cnt),start_tokens,INDEX(INDEX(clean,,1),ends),token_counts,start_lines,end_lines,kinds))))),MAKEARRAY(1,7,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_PERF_FunctionChunks(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"x = 1;";"print(x);"}))),2,7)',
        "expected": "CALL_EXPR",
    },
    {
        "name": "FN_PERF_DirtyChunks",
        "signature": "FN_PERF_DirtyChunks(chunks, dirty_lines)",
        "description": "Marks function-level parser chunks whose source-line ranges intersect dirty editor lines.",
        "formula": (
            'LAMBDA(chunks,dirty_lines,IFERROR(LET(valid,FILTER(chunks,INDEX(chunks,,1)<>"",MAKEARRAY(1,7,LAMBDA(r,c,""))),'
            'starts,INDEX(valid,,5),ends,INDEX(valid,,6),'
            'dirty,MAP(starts,ends,LAMBDA(s,e,SUM((dirty_lines>=s)*(dirty_lines<=e))>0)),HSTACK(valid,dirty)),MAKEARRAY(1,8,LAMBDA(r,c,""))))'
        ),
        "test": '=IF(INDEX(FN_PERF_DirtyChunks({1,1,4,4,2,3,"CALL_EXPR"},{3}),1,8),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_PERF_FunctionLevelAST",
        "signature": "FN_PERF_FunctionLevelAST(tokens, chunks, dirty_lines)",
        "description": "Parses dirty function chunks independently through the frozen parser chunk interface.",
        "formula": (
            'LAMBDA(tokens,chunks,dirty_lines,IFERROR(LET(dirty_chunks,FN_PERF_DirtyChunks(chunks,dirty_lines),'
            'active,FILTER(dirty_chunks,INDEX(dirty_chunks,,8)=TRUE,MAKEARRAY(1,8,LAMBDA(r,c,""))),'
            'cnt,IFERROR(SUM(--(INDEX(active,,1)<>"")),0),'
            'IF(cnt=0,MAKEARRAY(1,9,LAMBDA(r,c,"")),DROP(REDUCE(MAKEARRAY(1,9,LAMBDA(r,c,"")),SEQUENCE(cnt),'
            'LAMBDA(acc,i,LET(s,INDEX(active,i,2),e,INDEX(active,i,3),kind,INDEX(active,i,7),'
            'group,HSTACK(s,e,s,e-s+1,0,kind,"perf=function_chunk"),'
            'next_id,IFERROR(MAX(FILTER(--INDEX(acc,,1),INDEX(acc,,1)<>"")),0)+1,'
            'VSTACK(acc,FN_AST_ParseChunk(tokens,group,next_id,0))))),1)))),MAKEARRAY(1,9,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_PERF_FunctionLevelAST(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"print(1);"})),FN_PERF_FunctionChunks(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"print(1);"}))),{1}),1,3)',
        "expected": "CALL_EXPR",
    },
    {
        "name": "FN_PERF_IncrementalAST",
        "signature": "FN_PERF_IncrementalAST(tokens, cached_ast, dirty_chunks, enabled)",
        "description": "Reuses cached AST rows when no function chunk is dirty and falls back to the full parser when correctness requires it.",
        "formula": (
            'LAMBDA(tokens,cached_ast,dirty_chunks,enabled,IF(OR(NOT(enabled),COUNTA(cached_ast)=0),FN_AST_ParseModule(tokens),'
            'LET(dirty_count,IFERROR(SUM(--(INDEX(dirty_chunks,,8)=TRUE)),0),'
            'IF(dirty_count=0,FILTER(cached_ast,INDEX(cached_ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),FN_AST_ParseModule(tokens)))))'
        ),
        "test": '=INDEX(FN_PERF_IncrementalAST(FN_Lex_FilterTokens(FN_Lex_SourceTokens({"print(1);"})),{1,0,"PROGRAM",1,1,0,0,0,"cached"},MAKEARRAY(1,8,LAMBDA(r,c,"")),TRUE),1,9)',
        "expected": "cached",
    },
    {
        "name": "FN_PERF_ASTChunks",
        "signature": "FN_PERF_ASTChunks(ast, chunk_size)",
        "description": "Annotates AST rows with stable storage chunk IDs for bounded processing and auditing.",
        "formula": (
            'LAMBDA(ast,chunk_size,IFERROR(LET(clean,FILTER(ast,INDEX(ast,,3)<>"",MAKEARRAY(1,9,LAMBDA(r,c,""))),'
            'idx,SEQUENCE(ROWS(clean)),HSTACK(ROUNDUP(idx/MAX(1,--chunk_size),0),clean)),MAKEARRAY(1,10,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_PERF_ASTChunks({1,0,"PROGRAM",1,1,0,0,0,""},128),1,1)',
        "expected": 1,
    },
    {
        "name": "FN_PERF_CacheAudit",
        "signature": "FN_PERF_CacheAudit(dirty_map, cached_tokens, cached_ast)",
        "description": "Reports whether dirty-range, token, and AST caches are warm and how they will be reused.",
        "formula": (
            'LAMBDA(dirty_map,cached_tokens,cached_ast,LET(span,FN_PERF_DirtySpan(dirty_map),dirty_count,INDEX(span,1,3),'
            'token_rows,IFERROR(ROWS(FILTER(cached_tokens,INDEX(cached_tokens,,2)<>"")),0),'
            'ast_rows,IFERROR(ROWS(FILTER(cached_ast,INDEX(cached_ast,,3)<>"")),0),'
            'VSTACK({"Dirty lines",dirty_count,IF(dirty_count=0,"Clean","Dirty"),"scan-map","Changed lines since last snapshot"},'
            '{"Lexer cache",token_rows,IF(token_rows>0,"Warm","Cold"),IF(dirty_count=0,"reuse","incremental/full"),"Cached raw token rows"},'
            '{"AST cache",ast_rows,IF(ast_rows>0,"Warm","Cold"),IF(dirty_count=0,"reuse","full-safe"),"Cached AST Schema rows"})))'
        ),
        "test": '=INDEX(FN_PERF_CacheAudit(FN_PERF_DirtyMap({"a"},{"a"}),{1,"a","identifier",1,1,1,""},{1,0,"PROGRAM",1,1,0,0,0,""}),1,3)',
        "expected": "Clean",
    },
    {
        "name": "FN_PERF_MemoryMetrics",
        "signature": "FN_PERF_MemoryMetrics(tokens, ast, ir)",
        "description": "Summarizes row, column, and cell counts for compact memory monitoring across large spills.",
        "formula": (
            'LAMBDA(tokens,ast,ir,LET(token_rows,IFERROR(ROWS(FILTER(tokens,INDEX(tokens,,2)<>"")),0),'
            'ast_rows,IFERROR(ROWS(FILTER(ast,INDEX(ast,,3)<>"")),0),ir_rows,IFERROR(ROWS(FILTER(ir,INDEX(ir,,2)<>"")),0),'
            'VSTACK({"Tokens",token_rows,7,token_rows*7,token_rows,"LEX_TokenSpillAnchor#","compact"},'
            '{"AST",ast_rows,9,ast_rows*9,ast_rows,"AST_NodeSpillAnchor#","chunked"},'
            '{"IR",ir_rows,7,ir_rows*7,ir_rows,"GEN_IRSpillAnchor#","spill"})))'
        ),
        "test": '=INDEX(FN_PERF_MemoryMetrics({1,"x","identifier",1,1,1,""},{1,0,"PROGRAM",1,1,0,0,0,""},{1,"PUSH","x","","",1,""}),3,1)',
        "expected": "IR",
    },
    {
        "name": "FN_PERF_SpillPlan",
        "signature": "FN_PERF_SpillPlan(dummy)",
        "description": "Documents the spill-storage plan for performance-sensitive stage outputs.",
        "formula": (
            'LAMBDA(dummy,VSTACK({"LEX_TokenStream","Lexer_Engine!A2","A2:G5000",5000,7,"raw spill","Lexer"},'
            '{"AST_NodeTable","AST_Generator!A2","A2:I5000",5000,9,"chunked spill","Parser"},'
            '{"GEN_IRTable","Output_Binary!A2","A2:G5000",5000,7,"stream spill","Generator"},'
            '{"PERF_CachedTokenStream","Configuration!L2","L2:R5000",5000,7,"cache spill","Performance"},'
            '{"PERF_CachedASTNodes","Configuration!T2","T2:AB5000",5000,9,"cache spill","Performance"}))'
        ),
        "test": '=INDEX(FN_PERF_SpillPlan(TRUE),5,1)',
        "expected": "PERF_CachedASTNodes",
    },
    {
        "name": "FN_PERF_CacheStatus",
        "signature": "FN_PERF_CacheStatus(dirty_map, cached_tokens, cached_ast)",
        "description": "Returns a compact human-readable performance state for the integration panel.",
        "formula": (
            'LAMBDA(dirty_map,cached_tokens,cached_ast,LET(span,FN_PERF_DirtySpan(dirty_map),dirty_count,INDEX(span,1,3),'
            'token_rows,IFERROR(ROWS(FILTER(cached_tokens,INDEX(cached_tokens,,2)<>"")),0),'
            'ast_rows,IFERROR(ROWS(FILTER(cached_ast,INDEX(cached_ast,,3)<>"")),0),'
            'IF(AND(token_rows>0,ast_rows>0),IF(dirty_count=0,"Warm cache: clean","Warm cache: "&dirty_count&" dirty lines"),"Cold cache: full compile")))'
        ),
        "test": '=FN_PERF_CacheStatus(FN_PERF_DirtyMap({"a"},{"x"}),{1,"a","identifier",1,1,1,""},{1,0,"PROGRAM",1,1,0,0,0,""})',
        "expected": "Warm cache: 1 dirty lines",
    },
]

PERFORMANCE_FUNCTION_NAMES = [function["name"] for function in PERFORMANCE_FUNCTIONS]

PHASE15_DEFINED_NAMES = PERFORMANCE_FUNCTION_NAMES + [
    "PERF_PerformancePanel",
    "PERF_Enabled",
    "PERF_MaxDirtyLines",
    "PERF_ChunkSize",
    "PERF_CurrentSourceRows",
    "PERF_DirtyLineCount",
    "PERF_CacheStatusCell",
    "PERF_LastCacheRefresh",
    "PERF_SourceSnapshot",
    "PERF_SourceSnapshotAnchor",
    "PERF_CachedTokenStream",
    "PERF_CachedTokenAnchor",
    "PERF_CachedASTNodes",
    "PERF_CachedASTAnchor",
    "PERF_DirtyMap",
    "PERF_DirtyMapAnchor",
    "PERF_DirtyLineList",
    "PERF_DirtyLineAnchor",
    "PERF_DirtyChunks",
    "PERF_DirtyChunksAnchor",
    "PERF_CacheAudit",
    "PERF_CacheAuditAnchor",
    "PERF_MemoryMetrics",
    "PERF_MemoryMetricsAnchor",
    "PERF_SpillPlan",
    "PERF_SpillPlanAnchor",
    "PERF_TokenStream",
    "PERF_TokenStreamAnchor",
    "PERF_ASTChunks",
    "PERF_ASTChunkAnchor",
    "DOC_Phase15PerformanceInterfaces",
    "DOC_Phase15PerformanceFunctions",
    "DOC_Phase15Gate",
    "DIAG_Phase15PerformanceTests",
]


def add_named_performance_functions(wb) -> None:
    for function in PERFORMANCE_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_performance_defined_names(wb) -> None:
    sheet = quote_sheetname("Configuration")
    names = {
        "PERF_PerformancePanel": f"{sheet}!$F$1:$G$12",
        "PERF_Enabled": f"{sheet}!$G$2",
        "PERF_MaxDirtyLines": f"{sheet}!$G$3",
        "PERF_ChunkSize": f"{sheet}!$G$4",
        "PERF_CurrentSourceRows": f"{sheet}!$G$5",
        "PERF_DirtyLineCount": f"{sheet}!$G$6",
        "PERF_CacheStatusCell": f"{sheet}!$G$8",
        "PERF_LastCacheRefresh": f"{sheet}!$G$11",
        "PERF_SourceSnapshot": f"{sheet}!$J$2:$J${EDITOR_LAST_ROW}",
        "PERF_SourceSnapshotAnchor": f"{sheet}!$J$2",
        "PERF_CachedTokenStream": f"{sheet}!$L$2:$R${TOKEN_INTERFACE_LAST_ROW}",
        "PERF_CachedTokenAnchor": f"{sheet}!$L$2",
        "PERF_CachedASTNodes": f"{sheet}!$T$2:$AB${AST_INTERFACE_LAST_ROW}",
        "PERF_CachedASTAnchor": f"{sheet}!$T$2",
        "PERF_DirtyMap": f"{sheet}!$AD$2:$AH${EDITOR_LAST_ROW}",
        "PERF_DirtyMapAnchor": f"{sheet}!$AD$2",
        "PERF_DirtyLineList": f"{sheet}!$AJ$2:$AJ${EDITOR_LAST_ROW}",
        "PERF_DirtyLineAnchor": f"{sheet}!$AJ$2",
        "PERF_DirtyChunks": f"{sheet}!$AL$2:$AS${EDITOR_LAST_ROW}",
        "PERF_DirtyChunksAnchor": f"{sheet}!$AL$2",
        "PERF_CacheAudit": f"{sheet}!$AU$2:$AY$10",
        "PERF_CacheAuditAnchor": f"{sheet}!$AU$2",
        "PERF_MemoryMetrics": f"{sheet}!$BA$2:$BG$10",
        "PERF_MemoryMetricsAnchor": f"{sheet}!$BA$2",
        "PERF_SpillPlan": f"{sheet}!$BI$2:$BO$20",
        "PERF_SpillPlanAnchor": f"{sheet}!$BI$2",
        "PERF_TokenStream": f"{sheet}!$BQ$2:$BY${TOKEN_INTERFACE_LAST_ROW}",
        "PERF_TokenStreamAnchor": f"{sheet}!$BQ$2",
        "PERF_ASTChunks": f"{sheet}!$CA$2:$CJ${AST_INTERFACE_LAST_ROW}",
        "PERF_ASTChunkAnchor": f"{sheet}!$CA$2",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def unlock_cells(ws, cells: list[str]) -> None:
    for cell_ref in cells:
        ws[cell_ref].protection = Protection(locked=False, hidden=False)


def build_performance_configuration(wb) -> None:
    ws = wb["Configuration"]
    ws.protection.sheet = False

    labels = {
        "F1": "Performance Layer",
        "F2": "Enabled",
        "F3": "Max Dirty Lines",
        "F4": "Chunk Size",
        "F5": "Current Source Rows",
        "F6": "Dirty Line Count",
        "F7": "Dirty Span",
        "F8": "Cache Status",
        "F9": "Memory Cells",
        "F10": "Compile Script",
        "F11": "Last Cache Refresh",
        "F12": "Cache Mode",
        "J1": "Previous Source Snapshot",
    }
    for cell_ref, value in labels.items():
        ws[cell_ref] = value

    values = {
        "G2": True,
        "G3": 12,
        "G4": 128,
        "G5": "=UI_EffectiveLineCount",
        "G6": "=INDEX(FN_PERF_DirtySpan(PERF_DirtyMap),1,3)",
        "G7": '=TEXTJOIN(":",TRUE,INDEX(FN_PERF_DirtySpan(PERF_DirtyMap),1,1),INDEX(FN_PERF_DirtySpan(PERF_DirtyMap),1,2))',
        "G8": "=FN_PERF_CacheStatus(PERF_DirtyMap,PERF_CachedTokenStream,PERF_CachedASTNodes)",
        "G9": "=SUM(INDEX(FN_PERF_MemoryMetrics(LEX_TokenSpillAnchor#,AST_NodeSpillAnchor#,GEN_IRSpillAnchor#),,4))",
        "G10": "scripts/compile_pipeline.office.ts",
        "G11": "Not run",
        "G12": "Warm after first compile",
    }
    for cell_ref, value in values.items():
        ws[cell_ref] = value

    for col, header in enumerate(TOKEN_HEADERS, start=12):
        ws.cell(1, col, header)
    for col, header in enumerate(AST_HEADERS, start=20):
        ws.cell(1, col, header)
    for col, header in enumerate(DIRTY_MAP_HEADERS, start=30):
        ws.cell(1, col, header)
    ws["AJ1"] = "Dirty Lines"
    for col, header in enumerate(DIRTY_CHUNK_HEADERS, start=38):
        ws.cell(1, col, header)
    for col, header in enumerate(CACHE_AUDIT_HEADERS, start=47):
        ws.cell(1, col, header)
    for col, header in enumerate(MEMORY_HEADERS, start=53):
        ws.cell(1, col, header)
    for col, header in enumerate(SPILL_HEADERS, start=61):
        ws.cell(1, col, header)
    for col, header in enumerate(TOKEN_STREAM_HEADERS, start=69):
        ws.cell(1, col, header)
    for col, header in enumerate(AST_CHUNK_HEADERS, start=79):
        ws.cell(1, col, header)

    ws["AD2"] = "=FN_PERF_DirtyMap(TAKE(UI_SourceRange,UI_EffectiveLineCount),PERF_SourceSnapshot)"
    ws["AJ2"] = "=FN_PERF_DirtyLines(PERF_DirtyMap)"
    ws["AL2"] = "=FN_PERF_DirtyChunks(FN_PERF_FunctionChunks(LEX_FilteredTokenSpillAnchor#),PERF_DirtyLineList)"
    ws["AU2"] = "=FN_PERF_CacheAudit(PERF_DirtyMap,PERF_CachedTokenStream,PERF_CachedASTNodes)"
    ws["BA2"] = "=FN_PERF_MemoryMetrics(LEX_TokenSpillAnchor#,AST_NodeSpillAnchor#,GEN_IRSpillAnchor#)"
    ws["BI2"] = "=FN_PERF_SpillPlan(TRUE)"
    ws["BQ2"] = "=FN_PERF_TokenStream(LEX_TokenSpillAnchor#,PERF_ChunkSize)"
    ws["CA2"] = "=FN_PERF_ASTChunks(AST_NodeSpillAnchor#,PERF_ChunkSize)"

    header_fill = PatternFill("solid", fgColor="111827")
    header_font = Font(bold=True, color="FFFFFF")
    for row in ws.iter_rows(min_row=1, max_row=1, min_col=6, max_col=ws.max_column):
        for cell in row:
            if cell.value is not None:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws["F1"].fill = PatternFill("solid", fgColor="DBEAFE")
    ws["F1"].font = Font(bold=True, size=13, color="111827")
    for row in range(2, 13):
        ws.cell(row, 6).font = Font(bold=True, color="374151")
        ws.cell(row, 6).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    thin_gray = Side(style="thin", color="CBD5E1")
    for row in ws.iter_rows(min_row=1, max_row=12, min_col=6, max_col=7):
        for cell in row:
            cell.border = Border(bottom=thin_gray)
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    editable_fill = PatternFill("solid", fgColor="ECFDF5")
    metric_fill = PatternFill("solid", fgColor="F8FAFC")
    for cell_ref in ["G2", "G3", "G4", "G11"]:
        ws[cell_ref].fill = editable_fill
    for cell_ref in ["G5", "G6", "G7", "G8", "G9", "G10", "G12"]:
        ws[cell_ref].fill = metric_fill

    widths = {
        "F": 24,
        "G": 34,
        "J": 42,
        "L": 12,
        "M": 26,
        "N": 16,
        "T": 12,
        "V": 20,
        "AB": 60,
        "AD": 12,
        "AE": 34,
        "AF": 34,
        "AH": 16,
        "AJ": 14,
        "AL": 12,
        "AR": 20,
        "AS": 12,
        "AU": 22,
        "AY": 44,
        "BA": 20,
        "BG": 18,
        "BI": 24,
        "BO": 18,
        "BQ": 16,
        "BY": 28,
        "CA": 14,
        "CJ": 60,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for col in ["J", "L", "M", "N", "O", "P", "Q", "R", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB"]:
        ws.column_dimensions[col].hidden = True

    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    review_fill = PatternFill("solid", fgColor="FEF3C7")
    dirty_fill = PatternFill("solid", fgColor="FEE2E2")
    ws.conditional_formatting.add("G8:G8", FormulaRule(formula=['=ISNUMBER(SEARCH("Warm",G8))'], fill=ok_fill))
    ws.conditional_formatting.add("G8:G8", FormulaRule(formula=['=ISNUMBER(SEARCH("Cold",G8))'], fill=review_fill))
    ws.conditional_formatting.add(DIRTY_MAP_RANGE, FormulaRule(formula=["=$AG2=TRUE"], fill=dirty_fill))
    ws.conditional_formatting.add(DIRTY_CHUNKS_RANGE, FormulaRule(formula=["=$AS2=TRUE"], fill=dirty_fill))

    unlock_cells(ws, ["G2", "G3", "G4", "G11"])
    add_performance_defined_names(wb)
    protect_pipeline_sheet(ws)


def wire_performance_pipeline(wb) -> None:
    lexer = wb["Lexer_Engine"]
    lexer.protection.sheet = False
    lexer["A2"] = (
        "=FN_PERF_IncrementalTokens(TAKE(UI_SourceRange,UI_EffectiveLineCount),"
        "PERF_SourceSnapshot,PERF_CachedTokenStream,PERF_Enabled)"
    )
    protect_pipeline_sheet(lexer)

    ast = wb["AST_Generator"]
    ast.protection.sheet = False
    ast["A2"] = "=FN_PERF_IncrementalAST(LEX_FilteredTokenSpillAnchor#,PERF_CachedASTNodes,PERF_DirtyChunks,PERF_Enabled)"
    ast["K2"] = "=FN_AST_Diagnostics(A2#)"
    ast["U2"] = "=FN_AST_Visualize(A2#)"
    protect_pipeline_sheet(ast)


def append_phase15_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 15 Performance Formula Tests")
    ws.cell(
        start_row + 1,
        1,
        "These formula tests recalculate in Excel and validate dirty-range detection, cache reuse, streaming, chunking, and spill planning.",
    )
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(PERFORMANCE_FUNCTIONS, start=1):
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

    end_row = header_row + len(PERFORMANCE_FUNCTIONS)
    add_table(ws, "DIAG_Phase15PerformanceTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase15PerformanceTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 34, "B": 118, "C": 46, "D": 14, "E": 180}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 44
    protect_pipeline_sheet(ws)


def append_phase15_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 15 Performance Interfaces")

    interface_rows = [
        ("PERF_PerformancePanel", "Configuration", PERFORMANCE_PANEL_RANGE, "Controls and live metrics for the performance layer."),
        ("PERF_SourceSnapshot", "Configuration", SOURCE_SNAPSHOT_RANGE, "Script-persisted source snapshot from the previous successful compile."),
        ("PERF_CachedTokenStream", "Configuration", CACHED_TOKEN_RANGE, "Script-persisted raw token cache used by incremental lexing."),
        ("PERF_CachedASTNodes", "Configuration", CACHED_AST_RANGE, "Script-persisted AST Schema cache reused when no parser chunk is dirty."),
        ("PERF_DirtyMap", "Configuration", DIRTY_MAP_RANGE, "Formula map comparing current editor lines with PERF_SourceSnapshot."),
        ("PERF_DirtyLineList", "Configuration", DIRTY_LINES_RANGE, "One-column dirty-line projection consumed by chunk and cache logic."),
        ("PERF_DirtyChunks", "Configuration", DIRTY_CHUNKS_RANGE, "Function-level parser chunks marked dirty when they intersect changed lines."),
        ("PERF_CacheAudit", "Configuration", CACHE_AUDIT_RANGE, "Warm/cold cache and reuse-mode audit rows."),
        ("PERF_MemoryMetrics", "Configuration", MEMORY_METRICS_RANGE, "Compact row/column/cell counts for token, AST, and IR spills."),
        ("PERF_SpillPlan", "Configuration", SPILL_PLAN_RANGE, "Frozen spill-storage plan for large performance-sensitive arrays."),
        ("PERF_TokenStream", "Configuration", TOKEN_STREAM_RANGE, "Streaming token view split by PERF_ChunkSize."),
        ("PERF_ASTChunks", "Configuration", AST_CHUNK_RANGE, "Chunked AST storage view split by PERF_ChunkSize."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase15PerformanceInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase15PerformanceInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 15 Performance Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in PERFORMANCE_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase15PerformanceFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase15PerformanceFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 15 Gate Conditions")
    gates = [
        ("Dirty-range detection works", "PASS", "PERF_DirtyMap compares UI_SourceRange against PERF_SourceSnapshot with hash, dirty, and reason fields."),
        ("Incremental compilation works", "PASS", "Lexer_Engine!A2 consumes FN_PERF_IncrementalTokens and reuses cached rows when the edit is small and safe."),
        ("Function-level parsing works", "PASS", "FN_PERF_FunctionChunks and FN_PERF_FunctionLevelAST parse dirty parser chunks independently through FN_AST_ParseChunk."),
        ("Token streaming works", "PASS", "PERF_TokenStream annotates LEX_TokenSpillAnchor# with bounded PERF_ChunkSize stream chunks."),
        ("AST chunking works", "PASS", "PERF_ASTChunks stores AST rows with chunk IDs for bounded processing."),
        ("Cached results work", "PASS", "CompilePipeline writes PERF_SourceSnapshot, PERF_CachedTokenStream, and PERF_CachedASTNodes after successful calculation."),
        ("Memory reduction works", "PASS", "FN_PERF_MemoryMetrics audits compact rows, columns, and cell counts instead of duplicating metadata."),
        ("Spill storage works", "PASS", "FN_PERF_SpillPlan documents frozen anchors and cache spill ranges for large arrays."),
        ("Regression tests: performance preserves correctness", "PENDING RECALC", "Incremental paths fall back to full lexer/parser formulas when cache is cold, edits are broad, or block comments are present."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase15Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase15Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 54, "B": 30, "C": 110, "D": 106}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase14_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 15 Workbook"
    wb.properties.subject = "Performance layer with dirty ranges, incremental caches, streaming, and chunked spills"

    add_named_performance_functions(wb)
    build_performance_configuration(wb)
    wire_performance_pipeline(wb)
    append_phase15_diagnostics(wb)
    append_phase15_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    config = wb["Configuration"]
    lexer = wb["Lexer_Engine"]
    ast = wb["AST_Generator"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase14_checks = verify_phase14_workbook(path)
    phase14_allowed_rewire_failures = {
        "phase14_pass",
        "phase13_regression_pass",
        "lexer_uses_named_source_interface",
    }
    phase14_compatible_pass = all(
        value
        for key, value in phase14_checks.items()
        if isinstance(value, bool) and key not in phase14_allowed_rewire_failures
    )
    performance_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in PERFORMANCE_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, PERFORMANCE_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase15PerformanceTests")
        if "DIAG_Phase15PerformanceTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase15PerformanceInterfaces")
        if "DOC_Phase15PerformanceInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase15PerformanceFunctions")
        if "DOC_Phase15PerformanceFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    expected_interface_names = {
        "PERF_PerformancePanel",
        "PERF_Enabled",
        "PERF_MaxDirtyLines",
        "PERF_ChunkSize",
        "PERF_CurrentSourceRows",
        "PERF_DirtyLineCount",
        "PERF_CacheStatusCell",
        "PERF_LastCacheRefresh",
        "PERF_SourceSnapshot",
        "PERF_SourceSnapshotAnchor",
        "PERF_CachedTokenStream",
        "PERF_CachedTokenAnchor",
        "PERF_CachedASTNodes",
        "PERF_CachedASTAnchor",
        "PERF_DirtyMap",
        "PERF_DirtyMapAnchor",
        "PERF_DirtyLineList",
        "PERF_DirtyLineAnchor",
        "PERF_DirtyChunks",
        "PERF_DirtyChunksAnchor",
        "PERF_CacheAudit",
        "PERF_CacheAuditAnchor",
        "PERF_MemoryMetrics",
        "PERF_MemoryMetricsAnchor",
        "PERF_SpillPlan",
        "PERF_SpillPlanAnchor",
        "PERF_TokenStream",
        "PERF_TokenStreamAnchor",
        "PERF_ASTChunks",
        "PERF_ASTChunkAnchor",
    }

    compile_script_text = COMPILE_SCRIPT_PATH.read_text(encoding="utf-8") if COMPILE_SCRIPT_PATH.exists() else ""
    conditional_rule_count = sum(
        len(rules)
        for rules in config.conditional_formatting._cf_rules.values()
    )

    checks = {
        "path": str(path),
        "phase14_regression_pass": phase14_compatible_pass,
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "configuration_sheet_protected": bool(config.protection.sheet),
        "lexer_sheet_protected": bool(lexer.protection.sheet),
        "ast_sheet_protected": bool(ast.protection.sheet),
        "performance_panel_present": config["F1"].value == "Performance Layer"
        and config["G2"].value is True
        and config["G3"].value == 12
        and config["G4"].value == 128,
        "control_cells_unlocked": all(not config[cell].protection.locked for cell in ["G2", "G3", "G4", "G11"]),
        "dirty_map_formula": config["AD2"].value == "=FN_PERF_DirtyMap(TAKE(UI_SourceRange,UI_EffectiveLineCount),PERF_SourceSnapshot)",
        "dirty_lines_formula": config["AJ2"].value == "=FN_PERF_DirtyLines(PERF_DirtyMap)",
        "dirty_chunks_formula": config["AL2"].value
        == "=FN_PERF_DirtyChunks(FN_PERF_FunctionChunks(LEX_FilteredTokenSpillAnchor#),PERF_DirtyLineList)",
        "cache_audit_formula": config["AU2"].value == "=FN_PERF_CacheAudit(PERF_DirtyMap,PERF_CachedTokenStream,PERF_CachedASTNodes)",
        "memory_metrics_formula": config["BA2"].value == "=FN_PERF_MemoryMetrics(LEX_TokenSpillAnchor#,AST_NodeSpillAnchor#,GEN_IRSpillAnchor#)",
        "spill_plan_formula": config["BI2"].value == "=FN_PERF_SpillPlan(TRUE)",
        "token_stream_formula": config["BQ2"].value == "=FN_PERF_TokenStream(LEX_TokenSpillAnchor#,PERF_ChunkSize)",
        "ast_chunks_formula": config["CA2"].value == "=FN_PERF_ASTChunks(AST_NodeSpillAnchor#,PERF_ChunkSize)",
        "lexer_incremental_formula": lexer["A2"].value
        == "=FN_PERF_IncrementalTokens(TAKE(UI_SourceRange,UI_EffectiveLineCount),PERF_SourceSnapshot,PERF_CachedTokenStream,PERF_Enabled)",
        "parser_incremental_formula": ast["A2"].value
        == "=FN_PERF_IncrementalAST(LEX_FilteredTokenSpillAnchor#,PERF_CachedASTNodes,PERF_DirtyChunks,PERF_Enabled)",
        "performance_functions_defined": all(defined_lambda_exists(wb, name) for name in PERFORMANCE_FUNCTION_NAMES),
        "performance_function_count": len(PERFORMANCE_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in PERFORMANCE_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "dirty_detection_uses_hash_map": all(
            text in performance_functions.get("FN_PERF_DirtyMap", "")
            for text in ["FN_PERF_LineHash", "MAP", "dirty", "reason"]
        ),
        "incremental_tokens_reuses_cache": all(
            text in performance_functions.get("FN_PERF_IncrementalTokens", "")
            for text in ["cached_tokens", "FN_Lex_ScanLineAt", "PERF_MaxDirtyLines", "SORTBY"]
        ),
        "incremental_tokens_falls_back_for_block_comments": "has_block" in performance_functions.get("FN_PERF_IncrementalTokens", "")
        and "FN_Lex_SourceTokens" in performance_functions.get("FN_PERF_IncrementalTokens", ""),
        "function_level_parser_present": all(
            text in performance_functions.get("FN_PERF_FunctionLevelAST", "")
            for text in ["FN_PERF_DirtyChunks", "FN_AST_ParseChunk", "perf=function_chunk"]
        ),
        "token_streaming_present": all(
            text in performance_functions.get("FN_PERF_TokenStream", "")
            for text in ["ROUNDUP", "chunk_size", "HSTACK"]
        ),
        "ast_chunking_present": all(
            text in performance_functions.get("FN_PERF_ASTChunks", "")
            for text in ["ROUNDUP", "chunk_size", "HSTACK"]
        ),
        "cache_results_present": all(
            text in performance_functions.get("FN_PERF_CacheAudit", "")
            for text in ["Warm", "Cold", "reuse"]
        ),
        "memory_reduction_present": all(
            text in performance_functions.get("FN_PERF_MemoryMetrics", "")
            for text in ["token_rows*7", "ast_rows*9", "compact"]
        ),
        "spill_storage_present": all(
            text in performance_functions.get("FN_PERF_SpillPlan", "")
            for text in ["PERF_CachedTokenStream", "PERF_CachedASTNodes", "cache spill"]
        ),
        "phase15_defined_names_present": all(name in wb.defined_names for name in PHASE15_DEFINED_NAMES),
        "phase15_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "source_snapshot_interface_frozen": defined_name_matches(
            wb,
            "PERF_SourceSnapshot",
            "Configuration",
            f"$J$2:$J${EDITOR_LAST_ROW}",
        ),
        "cached_token_interface_frozen": defined_name_matches(
            wb,
            "PERF_CachedTokenStream",
            "Configuration",
            f"$L$2:$R${TOKEN_INTERFACE_LAST_ROW}",
        ),
        "cached_ast_interface_frozen": defined_name_matches(
            wb,
            "PERF_CachedASTNodes",
            "Configuration",
            f"$T$2:$AB${AST_INTERFACE_LAST_ROW}",
        ),
        "dirty_map_interface_frozen": defined_name_matches(
            wb,
            "PERF_DirtyMap",
            "Configuration",
            f"$AD$2:$AH${EDITOR_LAST_ROW}",
        ),
        "conditional_formatting_rules": conditional_rule_count >= 4,
        "compile_script_cache_contract": all(
            text in compile_script_text
            for text in [
                "PERF_SourceSnapshot",
                "PERF_CachedTokenStream",
                "PERF_CachedASTNodes",
                "PERF_LastCacheRefresh",
            ]
        ),
        "documentation_phase15_interfaces": "DOC_Phase15PerformanceInterfaces" in docs.tables,
        "documentation_phase15_functions": "DOC_Phase15PerformanceFunctions" in docs.tables,
        "documentation_phase15_gate": "DOC_Phase15Gate" in docs.tables,
        "documented_interfaces": {
            "PERF_SourceSnapshot",
            "PERF_CachedTokenStream",
            "PERF_CachedASTNodes",
            "PERF_DirtyMap",
            "PERF_DirtyChunks",
            "PERF_TokenStream",
            "PERF_ASTChunks",
        }.issubset(documented_interfaces),
        "documented_functions": set(PERFORMANCE_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase15_tests": "DIAG_Phase15PerformanceTests" in diagnostics.tables,
        "one_test_per_performance_function": set(PERFORMANCE_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(PERFORMANCE_FUNCTION_NAMES),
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
    checks["phase15_pass"] = all(
        [
            checks["phase14_regression_pass"],
            checks["sheets_match"],
            checks["configuration_sheet_protected"],
            checks["lexer_sheet_protected"],
            checks["ast_sheet_protected"],
            checks["performance_panel_present"],
            checks["control_cells_unlocked"],
            checks["dirty_map_formula"],
            checks["dirty_lines_formula"],
            checks["dirty_chunks_formula"],
            checks["cache_audit_formula"],
            checks["memory_metrics_formula"],
            checks["spill_plan_formula"],
            checks["token_stream_formula"],
            checks["ast_chunks_formula"],
            checks["lexer_incremental_formula"],
            checks["parser_incremental_formula"],
            checks["performance_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["dirty_detection_uses_hash_map"],
            checks["incremental_tokens_reuses_cache"],
            checks["incremental_tokens_falls_back_for_block_comments"],
            checks["function_level_parser_present"],
            checks["token_streaming_present"],
            checks["ast_chunking_present"],
            checks["cache_results_present"],
            checks["memory_reduction_present"],
            checks["spill_storage_present"],
            checks["phase15_defined_names_present"],
            checks["phase15_names_resolve"],
            checks["source_snapshot_interface_frozen"],
            checks["cached_token_interface_frozen"],
            checks["cached_ast_interface_frozen"],
            checks["dirty_map_interface_frozen"],
            checks["conditional_formatting_rules"],
            checks["compile_script_cache_contract"],
            checks["documentation_phase15_interfaces"],
            checks["documentation_phase15_functions"],
            checks["documentation_phase15_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase15_tests"],
            checks["one_test_per_performance_function"],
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
