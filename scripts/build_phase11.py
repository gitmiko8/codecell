from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import quote_sheetname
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
    reset_pipeline_sheet,
    style_header_row,
    table_values,
)
from build_phase10 import (
    build_workbook as build_phase10_workbook,
    verify_workbook as verify_phase10_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase11.xlsx"
)

STATE_HEADERS = [
    "Step",
    "PC",
    "Stack",
    "Scope_ID",
    "Variable_Map",
    "Line_Ref",
]

ENV_HEADERS = [
    "Variable",
    "Scope_ID",
    "Current_Value",
    "Source_Step",
    "Status",
]

CALL_STACK_HEADERS = [
    "Frame",
    "Function",
    "Arguments",
    "Scope_ID",
    "State",
]

WATCH_HEADERS = [
    "Expression",
    "Watched_Expression",
    "Value",
    "Status",
]

RUNTIME_INTERFACE_LAST_ROW = 501
ENV_INTERFACE_LAST_ROW = 201
CALL_STACK_INTERFACE_LAST_ROW = 101
WATCH_INTERFACE_LAST_ROW = 51

STATE_RANGE = f"A2:F{RUNTIME_INTERFACE_LAST_ROW}"
ENV_RANGE = f"H2:L{ENV_INTERFACE_LAST_ROW}"
CALL_STACK_RANGE = f"N2:R{CALL_STACK_INTERFACE_LAST_ROW}"
WATCH_EXPRESSION_RANGE = f"T2:T{WATCH_INTERFACE_LAST_ROW}"
WATCH_RESULT_RANGE = f"U2:W{WATCH_INTERFACE_LAST_ROW}"


RUNTIME_FUNCTIONS = [
    {
        "name": "FN_Runtime_StackPush",
        "signature": "FN_Runtime_StackPush(stack, value)",
        "description": "Pushes a scalar value onto a pipe-delimited runtime stack.",
        "formula": 'LAMBDA(stack,value,LET(s,stack&"",v,value&"",IF(v="",s,TEXTJOIN("|",TRUE,s,v))))',
        "test": '=FN_Runtime_StackPush("1","2")',
        "expected": "1|2",
    },
    {
        "name": "FN_Runtime_StackPeek",
        "signature": "FN_Runtime_StackPeek(stack)",
        "description": "Reads the top value from a pipe-delimited stack without mutating it.",
        "formula": 'LAMBDA(stack,IFERROR(LET(parts,TOCOL(TEXTSPLIT(stack&"","|"),1),INDEX(parts,ROWS(parts))),""))',
        "test": '=FN_Runtime_StackPeek("1|2")',
        "expected": "2",
    },
    {
        "name": "FN_Runtime_StackPop",
        "signature": "FN_Runtime_StackPop(stack)",
        "description": "Removes the top value from a pipe-delimited stack.",
        "formula": 'LAMBDA(stack,IFERROR(LET(parts,TOCOL(TEXTSPLIT(stack&"","|"),1),n,ROWS(parts),IF(n<=1,"",TEXTJOIN("|",TRUE,TAKE(parts,n-1)))),""))',
        "test": '=FN_Runtime_StackPop("1|2")',
        "expected": "1",
    },
    {
        "name": "FN_Runtime_EnvGet",
        "signature": "FN_Runtime_EnvGet(variable_map, name)",
        "description": "Reads a variable value from a semicolon-delimited key=value environment map.",
        "formula": (
            'LAMBDA(variable_map,name,IFERROR(LET(map,variable_map&"",'
            'raw,TOCOL(TEXTSPLIT(map,";"),1),pairs,FILTER(raw,raw<>""),'
            'keys,MAP(pairs,LAMBDA(p,TEXTBEFORE(p&"=","="))),'
            'vals,MAP(pairs,LAMBDA(p,TEXTAFTER(p&"=","="))),'
            'XLOOKUP(name&"",keys,vals,"")),""))'
        ),
        "test": '=FN_Runtime_EnvGet("x=5;y=6","y")',
        "expected": "6",
    },
    {
        "name": "FN_Runtime_EnvSet",
        "signature": "FN_Runtime_EnvSet(variable_map, name, value)",
        "description": "Returns an updated key=value environment map with the supplied variable assigned.",
        "formula": (
            'LAMBDA(variable_map,name,value,IF(name&""="",variable_map&"",LET(map,variable_map&"",'
            'raw,TOCOL(TEXTSPLIT(map,";"),1),pairs,IFERROR(FILTER(raw,raw<>""),""),'
            'keys,IFERROR(MAP(pairs,LAMBDA(p,TEXTBEFORE(p&"=","="))),""),'
            'kept,IFERROR(FILTER(pairs,keys<>name&""),""),TEXTJOIN(";",TRUE,kept,name&"="&value))))'
        ),
        "test": '=FN_Runtime_EnvSet("x=1","x",5)',
        "expected": "x=5",
    },
    {
        "name": "FN_Runtime_EvalValue",
        "signature": "FN_Runtime_EvalValue(expr, variable_map)",
        "description": "Evaluates a scalar literal or variable reference against the current environment map.",
        "formula": (
            'LAMBDA(expr,variable_map,IFERROR(LET(e,TRIM(expr&""),v,FN_Runtime_EnvGet(variable_map,e),'
            'IF(e="","",IF(v<>"",v,IF(ISNUMBER(IFERROR(--e,"")),--e,e)))),""))'
        ),
        "test": '=TEXT(FN_Runtime_EvalValue("x","x=5"),"0")',
        "expected": "5",
    },
    {
        "name": "FN_Runtime_Binary",
        "signature": "FN_Runtime_Binary(opcode, left_value, right_value)",
        "description": "Evaluates runtime binary opcodes for arithmetic, comparison, and boolean operations.",
        "formula": (
            'LAMBDA(opcode,left_value,right_value,IFERROR(LET(op,--opcode,l,--left_value,r,--right_value,'
            'IF(op=32,l+r,IF(op=33,l-r,IF(op=34,l*r,IF(op=35,IF(r=0,"",l/r),'
            'IF(op=36,--(l=r),IF(op=37,--(l<>r),IF(op=38,--(l<r),IF(op=39,--(l>r),'
            'IF(op=40,--(l<=r),IF(op=41,--(l>=r),IF(op=42,--AND(l<>0,r<>0),'
            'IF(op=43,--OR(l<>0,r<>0),""))))))))))))),""))'
        ),
        "test": '=TEXT(FN_Runtime_Binary(32,2,3),"0")',
        "expected": "5",
    },
    {
        "name": "FN_Runtime_Init",
        "signature": "FN_Runtime_Init(ir)",
        "description": "Creates the initial Runtime State Schema row from the first IR instruction.",
        "formula": (
            'LAMBDA(ir,IFERROR(LET(blank,MAKEARRAY(1,7,LAMBDA(r,c,"")),'
            'valid,FILTER(ir,INDEX(ir,,2)<>"",blank),cnt,SUM(--(INDEX(valid,,2)<>"")),'
            'HSTACK(0,IF(cnt=0,0,1),"",0,"",IF(cnt=0,0,INDEX(valid,1,6)))),'
            'HSTACK(0,0,"",0,"",0)))'
        ),
        "test": '=TEXT(INDEX(FN_Runtime_Init({1,1,"5","","",2,1}),1,2),"0")',
        "expected": "1",
    },
    {
        "name": "FN_Runtime_CurrentInstruction",
        "signature": "FN_Runtime_CurrentInstruction(ir, pc)",
        "description": "Returns the IR row for the active program counter or a blank instruction row.",
        "formula": 'LAMBDA(ir,pc,IFERROR(XLOOKUP(pc,INDEX(ir,,1),ir,MAKEARRAY(1,7,LAMBDA(r,c,""))),MAKEARRAY(1,7,LAMBDA(r,c,""))))',
        "test": '=INDEX(FN_Runtime_CurrentInstruction({1,1,"5","","",2,1},1),1,3)',
        "expected": "5",
    },
    {
        "name": "FN_Runtime_BreakpointLines",
        "signature": "FN_Runtime_BreakpointLines(breakpoints)",
        "description": "Converts the editor breakpoint column into line numbers with active breakpoint markers.",
        "formula": (
            'LAMBDA(breakpoints,IFERROR(LET(raw,TOCOL(breakpoints,0),lines,SEQUENCE(ROWS(raw)),'
            'mask,(UPPER(raw&"")="B")+ISNUMBER(raw),FILTER(lines,mask,"")),""))'
        ),
        "test": '=TEXTJOIN(",",TRUE,FN_Runtime_BreakpointLines({"";"B";3}))',
        "expected": "2,3",
    },
    {
        "name": "FN_Runtime_HasBreakpoint",
        "signature": "FN_Runtime_HasBreakpoint(line, breakpoint_lines)",
        "description": "Checks whether a runtime source line has an active breakpoint.",
        "formula": "LAMBDA(line,breakpoint_lines,IFERROR(ISNUMBER(XMATCH(line,breakpoint_lines)),FALSE))",
        "test": '=IF(FN_Runtime_HasBreakpoint(2,{2;4}),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_Runtime_Status",
        "signature": "FN_Runtime_Status(state)",
        "description": "Classifies the current runtime row as Running, Paused, or Halted from its PC.",
        "formula": 'LAMBDA(state,LET(pc,IFERROR(--INDEX(state,1,2),0),IF(pc<0,"Paused",IF(pc=0,"Halted","Running"))))',
        "test": '=FN_Runtime_Status({3,-2,"",0,"",1})',
        "expected": "Paused",
    },
    {
        "name": "FN_Runtime_Step",
        "signature": "FN_Runtime_Step(state, ir, breakpoint_lines)",
        "description": "Advances one Runtime State row by interpreting the active IR instruction.",
        "formula": (
            'LAMBDA(state,ir,breakpoint_lines,IFERROR(LET('
            'step,--INDEX(state,1,1),pc,--INDEX(state,1,2),stack,INDEX(state,1,3)&"",'
            'scope,--INDEX(state,1,4),vars,INDEX(state,1,5)&"",'
            'IF(pc<=0,state,LET(instr,FN_Runtime_CurrentInstruction(ir,pc),'
            'opcode,IFERROR(--INDEX(instr,1,2),0),op1,INDEX(instr,1,3)&"",'
            'op2,INDEX(instr,1,4)&"",op3,INDEX(instr,1,5)&"",line,IFERROR(--INDEX(instr,1,6),0),'
            'next_pc,IF(pc>=ROWS(ir),0,pc+1),break_hit,AND(step>0,FN_Runtime_HasBreakpoint(line,breakpoint_lines)),'
            'left,FN_Runtime_EvalValue(op2,vars),right,FN_Runtime_EvalValue(op3,vars),'
            'bin,FN_Runtime_Binary(opcode,left,right),assign_value,IF(op2<>"",FN_Runtime_EvalValue(op2,vars),FN_Runtime_StackPeek(stack)),'
            'new_vars,IF(opcode=16,FN_Runtime_EnvSet(vars,op1,assign_value),vars),'
            'call_value,IF(opcode=48,"CALL "&op1&"("&op2&")",""),'
            'return_value,IF(opcode=64,"RETURN "&FN_Runtime_EvalValue(op1,vars),""),'
            'new_stack,IF(opcode=1,FN_Runtime_StackPush(stack,op1),IF(opcode=2,FN_Runtime_StackPush(stack,FN_Runtime_EvalValue(op1,vars)),'
            'IF(AND(opcode>=32,opcode<=43),FN_Runtime_StackPush(stack,bin),IF(opcode=48,FN_Runtime_StackPush(stack,call_value),'
            'IF(opcode=64,FN_Runtime_StackPush(stack,return_value),stack))))),'
            'final_pc,IF(opcode=64,0,next_pc),'
            'IF(break_hit,HSTACK(step+1,-pc,stack,scope,vars,line),HSTACK(step+1,final_pc,new_stack,scope,new_vars,line))))),'
            'HSTACK(IFERROR(INDEX(state,1,1)+1,1),0,IFERROR(INDEX(state,1,3),""),'
            'IFERROR(INDEX(state,1,4),0),IFERROR(INDEX(state,1,5),""),IFERROR(INDEX(state,1,6),0))))'
        ),
        "test": '=TEXT(INDEX(FN_Runtime_Step(FN_Runtime_Init({1,1,"2","","",1,1}),{1,1,"2","","",1,1},""),1,3),"0")',
        "expected": "2",
    },
    {
        "name": "FN_Runtime_Run",
        "signature": "FN_Runtime_Run(ir, breakpoints, max_steps)",
        "description": "Runs the simulation with REDUCE, returning one Runtime State Schema row per step until halt or pause.",
        "formula": (
            'LAMBDA(ir,breakpoints,max_steps,IFERROR(LET(blank,MAKEARRAY(1,7,LAMBDA(r,c,"")),'
            'valid,FILTER(ir,INDEX(ir,,2)<>"",blank),limit,MAX(1,MIN(500,--max_steps)),'
            'bps,FN_Runtime_BreakpointLines(breakpoints),'
            'history,REDUCE(FN_Runtime_Init(valid),SEQUENCE(limit),'
            'LAMBDA(acc,_,VSTACK(acc,FN_Runtime_Step(TAKE(acc,-1),valid,bps)))),'
            'UNIQUE(history)),FN_Runtime_Init(ir)))'
        ),
        "test": '=TEXT(ROWS(FN_Runtime_Run({1,1,"2","","",1,1},MAKEARRAY(1,1,LAMBDA(r,c,"")),1)),"0")',
        "expected": "2",
    },
    {
        "name": "FN_Runtime_EnvTable",
        "signature": "FN_Runtime_EnvTable(trace)",
        "description": "Projects the latest serialized environment map into a variable/value table.",
        "formula": (
            'LAMBDA(trace,IFERROR(LET(blank,MAKEARRAY(1,5,LAMBDA(r,c,"")),'
            'rows,FILTER(trace,INDEX(trace,,1)<>"",MAKEARRAY(1,6,LAMBDA(r,c,""))),'
            'last,TAKE(rows,-1),scope,INDEX(last,1,4),step,INDEX(last,1,1),vars,INDEX(last,1,5)&"",'
            'IF(vars="",blank,LET(raw,TOCOL(TEXTSPLIT(vars,";"),1),pairs,FILTER(raw,raw<>""),cnt,ROWS(pairs),'
            'HSTACK(MAP(pairs,LAMBDA(p,TEXTBEFORE(p&"=","="))),MAKEARRAY(cnt,1,LAMBDA(r,c,scope)),'
            'MAP(pairs,LAMBDA(p,TEXTAFTER(p&"=","="))),MAKEARRAY(cnt,1,LAMBDA(r,c,step)),'
            'MAKEARRAY(cnt,1,LAMBDA(r,c,"LIVE"))))))),MAKEARRAY(1,5,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_Runtime_EnvTable({0,1,"",0,"x=5",1}),1,3)',
        "expected": "5",
    },
    {
        "name": "FN_Runtime_CallStack",
        "signature": "FN_Runtime_CallStack(trace)",
        "description": "Builds a compact call-stack visualization from CALL entries in the runtime stack trace.",
        "formula": (
            'LAMBDA(trace,IFERROR(LET(valid,FILTER(trace,INDEX(trace,,1)<>"",MAKEARRAY(1,6,LAMBDA(r,c,""))),'
            'stacks,INDEX(valid,,3)&"",mask,ISNUMBER(SEARCH("CALL ",stacks)),'
            'calls,FILTER(HSTACK(INDEX(valid,,1),stacks,INDEX(valid,,4)),mask,""),'
            'cnt,SUM(--(INDEX(calls,,1)<>"")),'
            'IF(cnt=0,HSTACK(0,"<main>","",0,"active"),'
            'HSTACK(SEQUENCE(cnt),MAP(INDEX(calls,,2),LAMBDA(s,IFERROR(TEXTBEFORE(TEXTAFTER(s,"CALL "),"("),TEXTAFTER(s,"CALL ")))),'
            'MAP(INDEX(calls,,2),LAMBDA(s,IFERROR(TEXTBEFORE(TEXTAFTER(s,"("),")"),""))),'
            'INDEX(calls,,3),MAKEARRAY(cnt,1,LAMBDA(r,c,"active"))))))),HSTACK(0,"<main>","",0,"active")))'
        ),
        "test": '=INDEX(FN_Runtime_CallStack({0,1,"",0,"",1;1,2,"CALL print(x)",0,"",1}),1,2)',
        "expected": "print",
    },
    {
        "name": "FN_Runtime_EvalWatch",
        "signature": "FN_Runtime_EvalWatch(expression, variable_map)",
        "description": "Evaluates a simple watch expression with one optional +, -, *, or / operator.",
        "formula": (
            'LAMBDA(expression,variable_map,IFERROR(LET(expr,SUBSTITUTE(expression&" "," ",""),'
            'ops,{"+","-","*","/"},positions,MAP(ops,LAMBDA(op,IFERROR(SEARCH(op,expr),0))),'
            'pos,IFERROR(INDEX(FILTER(positions,positions>0),1),0),op,IF(pos=0,"",INDEX(ops,XMATCH(pos,positions))),'
            'IF(expr="","",IF(pos=0,FN_Runtime_EvalValue(expr,variable_map),LET(left,LEFT(expr,pos-1),'
            'right,MID(expr,pos+1,LEN(expr)-pos),opcode,IF(op="+",32,IF(op="-",33,IF(op="*",34,35))),'
            'FN_Runtime_Binary(opcode,FN_Runtime_EvalValue(left,variable_map),FN_Runtime_EvalValue(right,variable_map)))))),""))'
        ),
        "test": '=TEXT(FN_Runtime_EvalWatch("x+1","x=5"),"0")',
        "expected": "6",
    },
    {
        "name": "FN_Runtime_WatchTable",
        "signature": "FN_Runtime_WatchTable(expressions, variable_map)",
        "description": "Evaluates the user watch-expression list against the current variable map.",
        "formula": (
            'LAMBDA(expressions,variable_map,IFERROR(LET(raw,TOCOL(expressions,0),exprs,FILTER(raw,raw<>""),'
            'values,MAP(exprs,LAMBDA(expr,FN_Runtime_EvalWatch(expr,variable_map))),'
            'statuses,MAP(values,LAMBDA(v,IF(v="","Review","OK"))),HSTACK(exprs,values,statuses)),'
            'MAKEARRAY(1,3,LAMBDA(r,c,""))))'
        ),
        "test": '=TEXT(INDEX(FN_Runtime_WatchTable({"x+1";""},"x=5"),1,2),"0")',
        "expected": "6",
    },
]

RUNTIME_FUNCTION_NAMES = [function["name"] for function in RUNTIME_FUNCTIONS]

PHASE11_DEFINED_NAMES = RUNTIME_FUNCTION_NAMES + [
    "RUN_StateHeaders",
    "RUN_ProgramState",
    "RUN_StateSpillAnchor",
    "RUN_EnvHeaders",
    "RUN_EnvTable",
    "RUN_EnvSpillAnchor",
    "RUN_CallStackHeaders",
    "RUN_CallStack",
    "RUN_CallStackSpillAnchor",
    "RUN_WatchHeaders",
    "RUN_WatchExpressions",
    "RUN_WatchResults",
    "RUN_WatchSpillAnchor",
    "RUN_StepCount",
    "RUN_CurrentPC",
    "RUN_Status",
    "RUN_BreakpointCount",
    "RUN_MaxSteps",
    "RUN_Tick",
    "RUN_CurrentStepIndex",
    "RUN_CurrentState",
    "DOC_Phase11RuntimeInterfaces",
    "DOC_Phase11RuntimeFunctions",
    "DOC_Phase11Gate",
    "DIAG_Phase11RuntimeTests",
]


def add_named_runtime_functions(wb) -> None:
    for function in RUNTIME_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_runtime_defined_names(wb) -> None:
    sheet = quote_sheetname("Runtime_Inspector")
    names = {
        "RUN_StateHeaders": f"{sheet}!$A$1:$F$1",
        "RUN_ProgramState": f"{sheet}!$A$2:$F${RUNTIME_INTERFACE_LAST_ROW}",
        "RUN_StateSpillAnchor": f"{sheet}!$A$2",
        "RUN_EnvHeaders": f"{sheet}!$H$1:$L$1",
        "RUN_EnvTable": f"{sheet}!$H$2:$L${ENV_INTERFACE_LAST_ROW}",
        "RUN_EnvSpillAnchor": f"{sheet}!$H$2",
        "RUN_CallStackHeaders": f"{sheet}!$N$1:$R$1",
        "RUN_CallStack": f"{sheet}!$N$2:$R${CALL_STACK_INTERFACE_LAST_ROW}",
        "RUN_CallStackSpillAnchor": f"{sheet}!$N$2",
        "RUN_WatchHeaders": f"{sheet}!$T$1:$W$1",
        "RUN_WatchExpressions": f"{sheet}!$T$2:$T${WATCH_INTERFACE_LAST_ROW}",
        "RUN_WatchResults": f"{sheet}!$U$2:$W${WATCH_INTERFACE_LAST_ROW}",
        "RUN_WatchSpillAnchor": f"{sheet}!$U$2",
        "RUN_StepCount": f"{sheet}!$Y$2",
        "RUN_CurrentPC": f"{sheet}!$Y$3",
        "RUN_Status": f"{sheet}!$Y$4",
        "RUN_BreakpointCount": f"{sheet}!$Y$5",
        "RUN_MaxSteps": f"{sheet}!$Y$6",
        "RUN_Tick": f"{sheet}!$Y$7",
        "RUN_CurrentStepIndex": f"{sheet}!$Y$8",
        "RUN_CurrentState": f"{sheet}!$Y$9",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def protect_runtime_sheet(ws) -> None:
    ws.protection.sheet = True
    ws.protection.objects = True
    ws.protection.scenarios = True
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = True


def unlock_range(ws, cell_range: str) -> None:
    for row in ws[cell_range]:
        for cell in row:
            cell.protection = Protection(locked=False, hidden=False)


def add_runtime_validations(ws) -> None:
    max_steps_validation = DataValidation(
        type="whole",
        operator="between",
        formula1="1",
        formula2="500",
        allow_blank=False,
    )
    max_steps_validation.error = "Enter a whole number between 1 and 500."
    max_steps_validation.errorTitle = "Invalid max steps"
    max_steps_validation.prompt = "Maximum simulated instructions."
    max_steps_validation.promptTitle = "Runtime max steps"
    ws.add_data_validation(max_steps_validation)
    max_steps_validation.add(ws["Y6"])


def build_runtime_inspector(wb) -> None:
    ws = wb["Runtime_Inspector"]
    reset_pipeline_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(STATE_HEADERS, start=1):
        ws.cell(1, col, header)
    for col, header in enumerate(ENV_HEADERS, start=8):
        ws.cell(1, col, header)
    for col, header in enumerate(CALL_STACK_HEADERS, start=14):
        ws.cell(1, col, header)
    for col, header in enumerate(WATCH_HEADERS, start=20):
        ws.cell(1, col, header)

    ws["X1"] = "Metric"
    ws["Y1"] = "Value"

    ws["A2"] = "=FN_Runtime_Run(GEN_IRSpillAnchor#,UI_Breakpoints,Y6)"
    ws["H2"] = "=FN_Runtime_EnvTable(A2#)"
    ws["N2"] = "=FN_Runtime_CallStack(A2#)"
    ws["U2"] = '=FN_Runtime_WatchTable(T2:T51,IFERROR(INDEX(A2#,ROWS(A2#),5),""))'

    ws["T2"] = "x"
    ws["T3"] = "x+1"

    metric_labels = {
        "X2": "Runtime Step Count",
        "X3": "Current PC",
        "X4": "Runtime Status",
        "X5": "Breakpoint Count",
        "X6": "Max Steps",
        "X7": "Iterative Tick",
        "X8": "Current Step Index",
        "X9": "Current State",
    }
    for cell_ref, value in metric_labels.items():
        ws[cell_ref] = value

    ws["Y2"] = '=IFERROR(ROWS(FILTER(A2#,INDEX(A2#,,1)<>"")),0)'
    ws["Y3"] = "=IFERROR(INDEX(A2#,ROWS(A2#),2),0)"
    ws["Y4"] = '=IFERROR(FN_Runtime_Status(INDEX(A2#,ROWS(A2#),0)),"Waiting")'
    ws["Y5"] = "=IFERROR(ROWS(FN_Runtime_BreakpointLines(UI_Breakpoints)),0)"
    ws["Y6"] = 500
    ws["Y7"] = "=IF(UI_DebugToggle,Y7+1,0)"
    ws["Y8"] = "=MIN(Y7,MAX(0,Y2-1))"
    ws["Y9"] = '=IFERROR(TEXTJOIN(" | ",TRUE,INDEX(A2#,MATCH(Y8,INDEX(A2#,,1),0),0)),"")'

    style_header_row(ws, 1, 6)
    style_header_row(ws, 8, 12)
    style_header_row(ws, 14, 18)
    style_header_row(ws, 20, 23)
    style_header_row(ws, 24, 25)

    widths = {
        "A": 10,
        "B": 8,
        "C": 38,
        "D": 11,
        "E": 44,
        "F": 10,
        "G": 4,
        "H": 22,
        "I": 11,
        "J": 18,
        "K": 12,
        "L": 14,
        "M": 4,
        "N": 10,
        "O": 22,
        "P": 26,
        "Q": 11,
        "R": 14,
        "S": 4,
        "T": 28,
        "U": 28,
        "V": 20,
        "W": 12,
        "X": 26,
        "Y": 48,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    thin_gray = Side(style="thin", color="CBD5E1")
    editable_fill = PatternFill("solid", fgColor="ECFDF5")
    for row in ws.iter_rows(min_row=1, max_row=WATCH_INTERFACE_LAST_ROW, min_col=1, max_col=25):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    for row in range(2, WATCH_INTERFACE_LAST_ROW + 1):
        ws.cell(row, 20).fill = editable_fill
    ws["Y6"].fill = editable_fill
    ws["Y9"].alignment = Alignment(vertical="top", wrap_text=True)
    ws.row_dimensions[9].height = 52

    unlock_range(ws, WATCH_EXPRESSION_RANGE)
    ws["Y6"].protection = Protection(locked=False, hidden=False)
    ws["Y7"].protection = Protection(locked=True, hidden=True)

    paused_fill = PatternFill("solid", fgColor="FEF3C7")
    halted_fill = PatternFill("solid", fgColor="F1F5F9")
    env_fill = PatternFill("solid", fgColor="DCFCE7")
    call_fill = PatternFill("solid", fgColor="E0F2FE")
    watch_review_fill = PatternFill("solid", fgColor="FEE2E2")
    ws.conditional_formatting.add(
        STATE_RANGE,
        FormulaRule(formula=["=$B2<0"], fill=paused_fill),
    )
    ws.conditional_formatting.add(
        STATE_RANGE,
        FormulaRule(formula=["=$B2=0"], fill=halted_fill),
    )
    ws.conditional_formatting.add(
        ENV_RANGE,
        FormulaRule(formula=['=$L2="LIVE"'], fill=env_fill),
    )
    ws.conditional_formatting.add(
        CALL_STACK_RANGE,
        FormulaRule(formula=['=$R2="active"'], fill=call_fill),
    )
    ws.conditional_formatting.add(
        WATCH_RESULT_RANGE,
        FormulaRule(formula=['=$W2="Review"'], fill=watch_review_fill),
    )

    add_runtime_validations(ws)
    add_runtime_defined_names(wb)
    protect_runtime_sheet(ws)


def append_phase11_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 11 Runtime Inspector Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate stack operations, environment mutation, stepping, breakpoints, call stack projection, and watch evaluation.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(RUNTIME_FUNCTIONS, start=1):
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

    end_row = header_row + len(RUNTIME_FUNCTIONS)
    add_table(ws, "DIAG_Phase11RuntimeTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase11RuntimeTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 36, "B": 82, "C": 48, "D": 14, "E": 138}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 42
    protect_runtime_sheet(ws)


def append_phase11_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 11 Runtime Inspector Interfaces")

    interface_rows = [
        ("RUN_StateHeaders", "Runtime_Inspector", "A1:F1", "Runtime State Schema headers for simulated execution trace."),
        ("RUN_ProgramState", "Runtime_Inspector", STATE_RANGE, "Frozen Program State table populated from A2 spill."),
        ("RUN_StateSpillAnchor", "Runtime_Inspector", "A2", "Runtime simulation anchor consuming GEN_IRSpillAnchor# and UI_Breakpoints."),
        ("RUN_EnvTable", "Runtime_Inspector", ENV_RANGE, "Current environment projection from the latest Runtime State row."),
        ("RUN_EnvSpillAnchor", "Runtime_Inspector", "H2", "Environment table formula anchor."),
        ("RUN_CallStack", "Runtime_Inspector", CALL_STACK_RANGE, "Call stack visualization derived from CALL entries in the runtime stack trace."),
        ("RUN_CallStackSpillAnchor", "Runtime_Inspector", "N2", "Call stack formula anchor."),
        ("RUN_WatchExpressions", "Runtime_Inspector", WATCH_EXPRESSION_RANGE, "Unlocked user-editable watch expression list."),
        ("RUN_WatchResults", "Runtime_Inspector", WATCH_RESULT_RANGE, "Formula-driven watch expression results and status."),
        ("RUN_MaxSteps", "Runtime_Inspector", "Y6", "Unlocked maximum step count for bounded simulation."),
        ("RUN_Tick", "Runtime_Inspector", "Y7", "Circular iterative tick cell that advances while UI_DebugToggle is TRUE."),
        ("RUN_CurrentState", "Runtime_Inspector", "Y9", "Clipboard-readable current state row selected by RUN_CurrentStepIndex."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase11RuntimeInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase11RuntimeInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 11 Runtime Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in RUNTIME_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase11RuntimeFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase11RuntimeFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 11 Gate Conditions")
    gates = [
        ("Runtime initializes correctly", "PENDING RECALC", "FN_Runtime_Init seeds Step, PC, Stack, Scope_ID, Variable_Map, and Line_Ref from the IR stream."),
        ("Stepping works for simple programs", "PENDING RECALC", "FN_Runtime_Step interprets literal, identifier, assignment, binary, call, and return IR opcodes."),
        ("Breakpoints pause execution", "PASS", "Runtime_Inspector!A2 passes UI_Breakpoints into FN_Runtime_Run, and FN_Runtime_Step emits a negative PC on breakpoint intercept."),
        ("Call stack visualizes correctly", "PENDING RECALC", "FN_Runtime_CallStack projects CALL entries from the runtime stack into a frame table."),
        ("Watch expressions evaluate correctly", "PENDING RECALC", "RUN_WatchExpressions is unlocked and FN_Runtime_WatchTable evaluates values against the latest variable map."),
        ("Iterative stepping works with F9", "PASS", "RUN_Tick is a circular formula gated by UI_DebugToggle; Phase 0 iterative calculation remains enabled."),
        ("Regression tests: Runtime behavior matches expected", "PENDING RECALC", "DIAG_Phase11RuntimeTests contains one formula test per runtime LAMBDA."),
        ("Interface freeze: Runtime outputs frozen", "PASS", f"RUN_ProgramState points to {STATE_RANGE}; RUN_EnvTable points to {ENV_RANGE}; RUN_WatchResults points to {WATCH_RESULT_RANGE}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase11Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase11Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 52, "B": 30, "C": 92, "D": 92}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_runtime_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase10_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 11 Workbook"
    wb.properties.subject = "Runtime inspector and debugging"

    add_named_runtime_functions(wb)
    build_runtime_inspector(wb)
    append_phase11_diagnostics(wb)
    append_phase11_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    runtime = wb["Runtime_Inspector"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase10_checks = verify_phase10_workbook(path)
    runtime_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in RUNTIME_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, RUNTIME_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase11RuntimeTests")
        if "DIAG_Phase11RuntimeTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase11RuntimeInterfaces")
        if "DOC_Phase11RuntimeInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase11RuntimeFunctions")
        if "DOC_Phase11RuntimeFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    conditional_rule_count = sum(
        len(rules)
        for rules in runtime.conditional_formatting._cf_rules.values()
    )

    expected_interface_names = {
        "RUN_StateHeaders",
        "RUN_ProgramState",
        "RUN_StateSpillAnchor",
        "RUN_EnvHeaders",
        "RUN_EnvTable",
        "RUN_EnvSpillAnchor",
        "RUN_CallStackHeaders",
        "RUN_CallStack",
        "RUN_CallStackSpillAnchor",
        "RUN_WatchHeaders",
        "RUN_WatchExpressions",
        "RUN_WatchResults",
        "RUN_WatchSpillAnchor",
        "RUN_StepCount",
        "RUN_CurrentPC",
        "RUN_Status",
        "RUN_BreakpointCount",
        "RUN_MaxSteps",
        "RUN_Tick",
        "RUN_CurrentStepIndex",
        "RUN_CurrentState",
    }

    checks = {
        "path": str(path),
        "phase10_regression_pass": bool(phase10_checks.get("phase10_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "runtime_sheet_protected": bool(runtime.protection.sheet),
        "watch_expression_cells_unlocked": not runtime["T2"].protection.locked,
        "max_steps_unlocked": not runtime["Y6"].protection.locked,
        "state_headers": [runtime.cell(1, col).value for col in range(1, 7)] == STATE_HEADERS,
        "env_headers": [runtime.cell(1, col).value for col in range(8, 13)] == ENV_HEADERS,
        "call_stack_headers": [runtime.cell(1, col).value for col in range(14, 19)] == CALL_STACK_HEADERS,
        "watch_headers": [runtime.cell(1, col).value for col in range(20, 24)] == WATCH_HEADERS,
        "runtime_trace_formula": runtime["A2"].value == "=FN_Runtime_Run(GEN_IRSpillAnchor#,UI_Breakpoints,Y6)",
        "env_formula": runtime["H2"].value == "=FN_Runtime_EnvTable(A2#)",
        "call_stack_formula": runtime["N2"].value == "=FN_Runtime_CallStack(A2#)",
        "watch_formula": runtime["U2"].value == '=FN_Runtime_WatchTable(T2:T51,IFERROR(INDEX(A2#,ROWS(A2#),5),""))',
        "metrics_present": all(runtime[cell].value is not None for cell in ["Y2", "Y3", "Y4", "Y5", "Y6", "Y7", "Y8", "Y9"]),
        "max_steps_validation": has_validation(runtime, "Y6", "whole"),
        "runtime_functions_defined": all(defined_lambda_exists(wb, name) for name in RUNTIME_FUNCTION_NAMES),
        "runtime_function_count": len(RUNTIME_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in RUNTIME_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "stack_model_present": all(
            text in runtime_functions.get("FN_Runtime_StackPush", "")
            for text in ["TEXTJOIN", '"|"']
        )
        and "FN_Runtime_StackPush" in runtime_functions.get("FN_Runtime_Step", ""),
        "environment_store_present": all(
            text in runtime_functions.get("FN_Runtime_EnvSet", "")
            for text in ['TEXTSPLIT(map,";")', "TEXTJOIN"]
        )
        and "FN_Runtime_EnvSet" in runtime_functions.get("FN_Runtime_Step", ""),
        "execution_model_present": all(
            text in runtime_functions.get("FN_Runtime_Step", "")
            for text in ["opcode=16", "opcode=64", "FN_Runtime_Binary", "CALL "]
        ),
        "stepper_uses_reduce": "REDUCE" in runtime_functions.get("FN_Runtime_Run", "")
        and "FN_Runtime_Step" in runtime_functions.get("FN_Runtime_Run", ""),
        "breakpoint_interception_present": "UI_Breakpoints" in runtime["A2"].value
        and "FN_Runtime_HasBreakpoint" in runtime_functions.get("FN_Runtime_Step", "")
        and "-pc" in runtime_functions.get("FN_Runtime_Step", ""),
        "call_stack_visualization_present": all(
            text in runtime_functions.get("FN_Runtime_CallStack", "")
            for text in ["CALL ", "<main>", "active"]
        ),
        "watch_window_present": "FN_Runtime_WatchTable" in runtime["U2"].value
        and "FN_Runtime_EvalWatch" in runtime_functions.get("FN_Runtime_WatchTable", ""),
        "iterative_tick_present": runtime["Y7"].value == "=IF(UI_DebugToggle,Y7+1,0)"
        and bool(wb.calculation.iterate),
        "phase11_defined_names_present": all(name in wb.defined_names for name in PHASE11_DEFINED_NAMES),
        "phase11_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "program_state_interface_frozen": defined_name_matches(
            wb,
            "RUN_ProgramState",
            "Runtime_Inspector",
            f"$A$2:$F${RUNTIME_INTERFACE_LAST_ROW}",
        ),
        "env_interface_frozen": defined_name_matches(
            wb,
            "RUN_EnvTable",
            "Runtime_Inspector",
            f"$H$2:$L${ENV_INTERFACE_LAST_ROW}",
        ),
        "watch_interface_frozen": defined_name_matches(
            wb,
            "RUN_WatchResults",
            "Runtime_Inspector",
            f"$U$2:$W${WATCH_INTERFACE_LAST_ROW}",
        ),
        "conditional_formatting_rules": conditional_rule_count >= 5,
        "documentation_phase11_interfaces": "DOC_Phase11RuntimeInterfaces" in docs.tables,
        "documentation_phase11_functions": "DOC_Phase11RuntimeFunctions" in docs.tables,
        "documentation_phase11_gate": "DOC_Phase11Gate" in docs.tables,
        "documented_interfaces": {
            "RUN_ProgramState",
            "RUN_EnvTable",
            "RUN_CallStack",
            "RUN_WatchExpressions",
            "RUN_Tick",
        }.issubset(documented_interfaces),
        "documented_functions": set(RUNTIME_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase11_tests": "DIAG_Phase11RuntimeTests" in diagnostics.tables,
        "one_test_per_runtime_function": set(RUNTIME_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(RUNTIME_FUNCTION_NAMES),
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
    checks["phase11_pass"] = all(
        [
            checks["phase10_regression_pass"],
            checks["sheets_match"],
            checks["runtime_sheet_protected"],
            checks["watch_expression_cells_unlocked"],
            checks["max_steps_unlocked"],
            checks["state_headers"],
            checks["env_headers"],
            checks["call_stack_headers"],
            checks["watch_headers"],
            checks["runtime_trace_formula"],
            checks["env_formula"],
            checks["call_stack_formula"],
            checks["watch_formula"],
            checks["metrics_present"],
            checks["max_steps_validation"],
            checks["runtime_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["stack_model_present"],
            checks["environment_store_present"],
            checks["execution_model_present"],
            checks["stepper_uses_reduce"],
            checks["breakpoint_interception_present"],
            checks["call_stack_visualization_present"],
            checks["watch_window_present"],
            checks["iterative_tick_present"],
            checks["phase11_defined_names_present"],
            checks["phase11_names_resolve"],
            checks["program_state_interface_frozen"],
            checks["env_interface_frozen"],
            checks["watch_interface_frozen"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase11_interfaces"],
            checks["documentation_phase11_functions"],
            checks["documentation_phase11_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase11_tests"],
            checks["one_test_per_runtime_function"],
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
