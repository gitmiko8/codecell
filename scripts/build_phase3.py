from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter, quote_sheetname, range_boundaries

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style, protect_pipeline_sheet, style_title
from build_phase1 import add_table, replace_defined_name, resolve_defined_name
from build_phase2 import build_workbook as build_phase2_workbook, verify_workbook as verify_phase2_workbook


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase3.xlsx"
)


FUNCTIONS = [
    {
        "category": "Array",
        "name": "FN_Array_Slice",
        "signature": "FN_Array_Slice(arr, start, count)",
        "description": "Returns count rows from arr starting at a 1-based row offset.",
        "formula": 'LAMBDA(arr,start,count,LET(s,MAX(1,start),n,MAX(0,count),IF(n=0,"",IFERROR(TAKE(DROP(arr,s-1),n),""))))',
        "test": '=TEXTJOIN(",",TRUE,FN_Array_Slice({1;2;3;4},2,2))',
        "expected": "2,3",
    },
    {
        "category": "Array",
        "name": "FN_Array_Filter",
        "signature": "FN_Array_Filter(arr, include, if_empty)",
        "description": "Filters arr with an include mask and returns a fallback for empty results.",
        "formula": 'LAMBDA(arr,include,if_empty,IFERROR(FILTER(arr,include,IF(ISOMITTED(if_empty),"",if_empty)),""))',
        "test": '=TEXTJOIN(",",TRUE,FN_Array_Filter({1;2;3;4},{FALSE;TRUE;FALSE;TRUE},""))',
        "expected": "2,4",
    },
    {
        "category": "Array",
        "name": "FN_Array_Map",
        "signature": "FN_Array_Map(arr, fn)",
        "description": "Applies a supplied LAMBDA to each element of arr.",
        "formula": 'LAMBDA(arr,fn,IFERROR(MAP(arr,fn),""))',
        "test": '=TEXTJOIN(",",TRUE,FN_Array_Map({1;2;3},LAMBDA(x,x*2)))',
        "expected": "2,4,6",
    },
    {
        "category": "Array",
        "name": "FN_Array_Reduce",
        "signature": "FN_Array_Reduce(arr, initial, fn)",
        "description": "Reduces arr from an initial accumulator using a supplied two-argument LAMBDA.",
        "formula": 'LAMBDA(arr,initial,fn,IFERROR(REDUCE(initial,arr,fn),initial))',
        "test": '=TEXT(FN_Array_Reduce({1;2;3},0,LAMBDA(a,b,a+b)),"0")',
        "expected": "6",
    },
    {
        "category": "Array",
        "name": "FN_Array_Find",
        "signature": "FN_Array_Find(arr, lookup)",
        "description": "Returns the first exact match from a one-dimensional array, or blank when absent.",
        "formula": 'LAMBDA(arr,lookup,IFERROR(XLOOKUP(lookup,arr,arr,""),""))',
        "test": '=FN_Array_Find({"a";"b";"c"},"b")',
        "expected": "b",
    },
    {
        "category": "Array",
        "name": "FN_Array_IndexOf",
        "signature": "FN_Array_IndexOf(arr, lookup)",
        "description": "Returns the 1-based exact-match position in a one-dimensional array, or 0 when absent.",
        "formula": "LAMBDA(arr,lookup,IFERROR(XMATCH(lookup,arr,0),0))",
        "test": '=TEXT(FN_Array_IndexOf({"a";"b";"c"},"c"),"0")',
        "expected": "3",
    },
    {
        "category": "Array",
        "name": "FN_Array_Unique",
        "signature": "FN_Array_Unique(arr)",
        "description": "Returns unique rows or values from arr.",
        "formula": 'LAMBDA(arr,IFERROR(UNIQUE(arr),""))',
        "test": '=TEXTJOIN(",",TRUE,FN_Array_Unique({"a";"b";"a"}))',
        "expected": "a,b",
    },
    {
        "category": "Array",
        "name": "FN_Array_Flatten",
        "signature": "FN_Array_Flatten(arr)",
        "description": "Flattens arr to a single column, ignoring blanks.",
        "formula": 'LAMBDA(arr,IFERROR(TOCOL(arr,1),""))',
        "test": '=TEXTJOIN(",",TRUE,FN_Array_Flatten({1,2;3,4}))',
        "expected": "1,2,3,4",
    },
    {
        "category": "Array",
        "name": "FN_Array_Concat",
        "signature": "FN_Array_Concat(arr1, arr2)",
        "description": "Stacks two arrays vertically while preserving a non-empty side when the other side is empty.",
        "formula": 'LAMBDA(arr1,arr2,IF(COUNTA(arr1)=0,arr2,IF(COUNTA(arr2)=0,arr1,IFERROR(VSTACK(arr1,arr2),""))))',
        "test": '=TEXTJOIN(",",TRUE,FN_Array_Concat({1;2},{3;4}))',
        "expected": "1,2,3,4",
    },
    {
        "category": "Array",
        "name": "FN_Array_Reverse",
        "signature": "FN_Array_Reverse(arr)",
        "description": "Returns arr with row order reversed.",
        "formula": "LAMBDA(arr,IFERROR(INDEX(arr,SEQUENCE(ROWS(arr),,ROWS(arr),-1),SEQUENCE(,COLUMNS(arr))),\"\"))",
        "test": '=TEXTJOIN(",",TRUE,FN_Array_Reverse({1;2;3}))',
        "expected": "3,2,1",
    },
    {
        "category": "Text",
        "name": "FN_Text_Trim",
        "signature": "FN_Text_Trim(txt)",
        "description": "Normalizes text by applying CLEAN and TRIM.",
        "formula": 'LAMBDA(txt,TRIM(CLEAN(txt&"")))',
        "test": '=FN_Text_Trim("  a   b  ")',
        "expected": "a b",
    },
    {
        "category": "Text",
        "name": "FN_Text_Split",
        "signature": "FN_Text_Split(txt, delimiter)",
        "description": "Splits text by a delimiter into a dynamic array.",
        "formula": 'LAMBDA(txt,delimiter,IFERROR(TEXTSPLIT(txt&"",delimiter),""))',
        "test": '=TEXTJOIN("|",TRUE,FN_Text_Split("a,b,c",","))',
        "expected": "a|b|c",
    },
    {
        "category": "Text",
        "name": "FN_Text_Join",
        "signature": "FN_Text_Join(arr, delimiter)",
        "description": "Joins non-empty array values with a delimiter.",
        "formula": 'LAMBDA(arr,delimiter,TEXTJOIN(delimiter,TRUE,arr))',
        "test": '=FN_Text_Join({"a","b","c"},"|")',
        "expected": "a|b|c",
    },
    {
        "category": "Text",
        "name": "FN_Text_Replace",
        "signature": "FN_Text_Replace(txt, old, new)",
        "description": "Replaces all occurrences of old text with new text.",
        "formula": 'LAMBDA(txt,old,new,SUBSTITUTE(txt&"",old,new))',
        "test": '=FN_Text_Replace("a-b-c","-","_")',
        "expected": "a_b_c",
    },
    {
        "category": "Text",
        "name": "FN_Text_Contains",
        "signature": "FN_Text_Contains(txt, needle)",
        "description": "Returns TRUE when needle appears in txt.",
        "formula": 'LAMBDA(txt,needle,ISNUMBER(SEARCH(needle,txt&"")))',
        "test": '=IF(FN_Text_Contains("alpha","ph"),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "category": "Text",
        "name": "FN_Text_StartsWith",
        "signature": "FN_Text_StartsWith(txt, prefix)",
        "description": "Returns TRUE when txt begins with prefix.",
        "formula": 'LAMBDA(txt,prefix,LEFT(txt&"",LEN(prefix))=prefix)',
        "test": '=IF(FN_Text_StartsWith("alpha","al"),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "category": "Text",
        "name": "FN_Text_EndsWith",
        "signature": "FN_Text_EndsWith(txt, suffix)",
        "description": "Returns TRUE when txt ends with suffix.",
        "formula": 'LAMBDA(txt,suffix,RIGHT(txt&"",LEN(suffix))=suffix)',
        "test": '=IF(FN_Text_EndsWith("alpha","ha"),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "category": "Text",
        "name": "FN_Text_Escape",
        "signature": "FN_Text_Escape(txt)",
        "description": "Escapes backslashes, quotes, newlines, carriage returns, and tabs.",
        "formula": 'LAMBDA(txt,LET(t,txt&"",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(t,CHAR(92),CHAR(92)&CHAR(92)),CHAR(34),CHAR(92)&CHAR(34)),CHAR(10),CHAR(92)&"n"),CHAR(13),CHAR(92)&"r"),CHAR(9),CHAR(92)&"t")))',
        "test": '=FN_Text_Escape("a"&CHAR(10)&CHAR(34))',
        "expected": 'a\\n\\"',
    },
    {
        "category": "Text",
        "name": "FN_Text_Unescape",
        "signature": "FN_Text_Unescape(txt)",
        "description": "Unescapes tab, carriage-return, newline, quote, and backslash sequences.",
        "formula": 'LAMBDA(txt,LET(t,txt&"",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(t,CHAR(92)&"t",CHAR(9)),CHAR(92)&"r",CHAR(13)),CHAR(92)&"n",CHAR(10)),CHAR(92)&CHAR(34),CHAR(34)),CHAR(92)&CHAR(92),CHAR(92))))',
        "test": '=TEXT(LEN(FN_Text_Unescape("a\\n")),"0")',
        "expected": "2",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_FindNode",
        "signature": "FN_Tree_FindNode(tree, node_id)",
        "description": "Returns the row whose first column equals node_id.",
        "formula": 'LAMBDA(tree,node_id,IFERROR(FILTER(tree,INDEX(tree,,1)=node_id,""),""))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_FindNode({1,0;2,1;3,1;4,2},2))',
        "expected": "2,1",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_GetChildren",
        "signature": "FN_Tree_GetChildren(tree, parent_id)",
        "description": "Returns rows whose second column equals parent_id.",
        "formula": 'LAMBDA(tree,parent_id,IFERROR(FILTER(tree,INDEX(tree,,2)=parent_id,""),""))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_GetChildren({1,0;2,1;3,1;4,2},1))',
        "expected": "2,1,3,1",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_GetParent",
        "signature": "FN_Tree_GetParent(tree, node_id)",
        "description": "Returns the parent row for node_id, or blank for a root node.",
        "formula": 'LAMBDA(tree,node_id,LET(parent,IFERROR(XLOOKUP(node_id,INDEX(tree,,1),INDEX(tree,,2),""),""),IF(OR(parent="",parent=0),"",FN_Tree_FindNode(tree,parent))))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_GetParent({1,0;2,1;3,1;4,2},4))',
        "expected": "2,1",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_GetAncestors",
        "signature": "FN_Tree_GetAncestors(tree, node_id)",
        "description": "Returns ancestor node IDs nearest-first using SCAN rather than recursion.",
        "formula": 'LAMBDA(tree,node_id,LET(ids,INDEX(tree,,1),parents,INDEX(tree,,2),chain,SCAN(node_id,SEQUENCE(ROWS(tree)),LAMBDA(current,_,IFERROR(XLOOKUP(current,ids,parents,""),""))),IFERROR(FILTER(chain,(chain<>"")*(chain<>0)),"")))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_GetAncestors({1,0;2,1;3,1;4,2},4))',
        "expected": "2,1",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_GetDescendants",
        "signature": "FN_Tree_GetDescendants(tree, node_id)",
        "description": "Returns descendant node IDs by iteratively expanding child sets with REDUCE.",
        "formula": 'LAMBDA(tree,node_id,LET(ids,INDEX(tree,,1),parents,INDEX(tree,,2),seed,TEXT(node_id,"0"),csv,REDUCE(seed,SEQUENCE(ROWS(tree)),LAMBDA(acc,_,LET(current,--TOCOL(TEXTSPLIT(acc,",")),kids,FILTER(ids,ISNUMBER(XMATCH(parents,current)),""),merged,TEXTJOIN(",",TRUE,acc,IFERROR(TEXTJOIN(",",TRUE,kids),"")),TEXTJOIN(",",TRUE,UNIQUE(TOCOL(TEXTSPLIT(merged,","))))))),all_ids,--TOCOL(TEXTSPLIT(csv,",")),IFERROR(FILTER(all_ids,all_ids<>node_id),"")))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_GetDescendants({1,0;2,1;3,1;4,2},1))',
        "expected": "2,3,4",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_GetSiblings",
        "signature": "FN_Tree_GetSiblings(tree, node_id)",
        "description": "Returns rows sharing node_id's parent, excluding node_id itself.",
        "formula": 'LAMBDA(tree,node_id,LET(ids,INDEX(tree,,1),parents,INDEX(tree,,2),parent,IFERROR(XLOOKUP(node_id,ids,parents,""),""),IF(OR(parent="",parent=0),"",IFERROR(FILTER(tree,(parents=parent)*(ids<>node_id),""),""))))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_GetSiblings({1,0;2,1;3,1;4,2},2))',
        "expected": "3,1",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_WalkPreorder",
        "signature": "FN_Tree_WalkPreorder(tree, root_id)",
        "description": "Returns subtree node IDs ordered root-first by computed depth and node order.",
        "formula": 'LAMBDA(tree,root_id,LET(rows,FN_Tree_Subtree(tree,root_id),ids,INDEX(rows,,1),IFERROR(SORTBY(ids,MAP(ids,LAMBDA(id,FN_Tree_Depth(tree,id))),1,ids,1),"")))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_WalkPreorder({1,0;2,1;3,1;4,2},1))',
        "expected": "1,2,3,4",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_WalkPostorder",
        "signature": "FN_Tree_WalkPostorder(tree, root_id)",
        "description": "Returns subtree node IDs ordered deepest-first by computed depth and node order.",
        "formula": 'LAMBDA(tree,root_id,LET(rows,FN_Tree_Subtree(tree,root_id),ids,INDEX(rows,,1),IFERROR(SORTBY(ids,MAP(ids,LAMBDA(id,FN_Tree_Depth(tree,id))),-1,ids,1),"")))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_WalkPostorder({1,0;2,1;3,1;4,2},1))',
        "expected": "4,2,3,1",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_Depth",
        "signature": "FN_Tree_Depth(tree, node_id)",
        "description": "Counts ancestors for node_id using iterative parent scanning.",
        "formula": 'LAMBDA(tree,node_id,LET(ids,INDEX(tree,,1),parents,INDEX(tree,,2),chain,SCAN(node_id,SEQUENCE(ROWS(tree)),LAMBDA(current,_,IFERROR(XLOOKUP(current,ids,parents,""),""))),IFERROR(ROWS(FILTER(chain,(chain<>"")*(chain<>0))),0)))',
        "test": '=TEXT(FN_Tree_Depth({1,0;2,1;3,1;4,2},4),"0")',
        "expected": "2",
    },
    {
        "category": "Tree",
        "name": "FN_Tree_Subtree",
        "signature": "FN_Tree_Subtree(tree, node_id)",
        "description": "Returns rows for node_id and all descendants.",
        "formula": 'LAMBDA(tree,node_id,LET(ids,INDEX(tree,,1),subtree_ids,VSTACK(node_id,FN_Tree_GetDescendants(tree,node_id)),IFERROR(FILTER(tree,ISNUMBER(XMATCH(ids,subtree_ids)),""),"")))',
        "test": '=TEXTJOIN(",",TRUE,FN_Tree_Subtree({1,0;2,1;3,1;4,2},2))',
        "expected": "2,1,4,2",
    },
    {
        "category": "State",
        "name": "FN_State_Init",
        "signature": "FN_State_Init()",
        "description": "Creates a generic key/value state table with standard runtime fields.",
        "formula": 'LAMBDA(VSTACK({"Key","Value"},{"PC",1},{"Stack",""},{"Scope_ID",0},{"Variable_Map",""},{"Status","Ready"}))',
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_State_Init(),,1))',
        "expected": "Key|PC|Stack|Scope_ID|Variable_Map|Status",
    },
    {
        "category": "State",
        "name": "FN_State_Update",
        "signature": "FN_State_Update(state, key, value)",
        "description": "Updates a state key in place or appends it when absent.",
        "formula": 'LAMBDA(state,key,value,LET(keys,INDEX(state,,1),vals,INDEX(state,,2),body_keys,DROP(keys,1),body_vals,DROP(vals,1),IF(ISNUMBER(XMATCH(key,body_keys)),VSTACK(TAKE(state,1),HSTACK(body_keys,IF(body_keys=key,value,body_vals))),VSTACK(state,HSTACK(key,value)))))',
        "test": '=TEXT(FN_State_Get(FN_State_Update(FN_State_Init(),"PC",7),"PC"),"0")',
        "expected": "7",
    },
    {
        "category": "State",
        "name": "FN_State_Get",
        "signature": "FN_State_Get(state, key)",
        "description": "Reads a value from a generic state table.",
        "formula": 'LAMBDA(state,key,IFERROR(XLOOKUP(key,INDEX(state,,1),INDEX(state,,2),""),""))',
        "test": '=FN_State_Get(FN_State_Init(),"Status")',
        "expected": "Ready",
    },
    {
        "category": "State",
        "name": "FN_State_GetStack",
        "signature": "FN_State_GetStack(state)",
        "description": "Reads the serialized stack value from a state table.",
        "formula": 'LAMBDA(state,FN_State_Get(state,"Stack"))',
        "test": '=FN_State_GetStack(FN_State_Push(FN_State_Init(),"x"))',
        "expected": "x",
    },
    {
        "category": "State",
        "name": "FN_State_Push",
        "signature": "FN_State_Push(state, value)",
        "description": "Pushes a value onto the serialized stack field.",
        "formula": 'LAMBDA(state,value,LET(stack,FN_State_GetStack(state),FN_State_Update(state,"Stack",TEXTJOIN("|",TRUE,stack,value))))',
        "test": '=FN_State_GetStack(FN_State_Push(FN_State_Push(FN_State_Init(),"x"),"y"))',
        "expected": "x|y",
    },
    {
        "category": "State",
        "name": "FN_State_Pop",
        "signature": "FN_State_Pop(state)",
        "description": "Removes the top serialized stack value and returns the updated state.",
        "formula": 'LAMBDA(state,LET(stack,FN_State_GetStack(state),parts,TEXTSPLIT(stack,"|"),n,COLUMNS(parts),new_stack,IF(OR(stack="",n<=1),"",TEXTJOIN("|",TRUE,TAKE(parts,,n-1))),FN_State_Update(state,"Stack",new_stack)))',
        "test": '=FN_State_GetStack(FN_State_Pop(FN_State_Push(FN_State_Push(FN_State_Init(),"x"),"y")))',
        "expected": "x",
    },
    {
        "category": "State",
        "name": "FN_State_CurrentScope",
        "signature": "FN_State_CurrentScope(state)",
        "description": "Reads the current Scope_ID from a state table.",
        "formula": 'LAMBDA(state,FN_State_Get(state,"Scope_ID"))',
        "test": '=TEXT(FN_State_CurrentScope(FN_State_Update(FN_State_Init(),"Scope_ID",3)),"0")',
        "expected": "3",
    },
    {
        "category": "Diagnostic",
        "name": "FN_Diag_New",
        "signature": "FN_Diag_New(severity, code, line, column, message, stage, fix_id, confidence)",
        "description": "Builds one diagnostic row matching the shared Diagnostic Schema.",
        "formula": "LAMBDA(severity,code,line,column,message,stage,fix_id,confidence,HSTACK(1,severity,code,line,column,message,stage,fix_id,confidence))",
        "test": '=TEXTJOIN("|",TRUE,FN_Diag_New("Error","E1",2,3,"msg","StageA",0,0.9))',
        "expected": "1|Error|E1|2|3|msg|StageA|0|0.9",
    },
    {
        "category": "Diagnostic",
        "name": "FN_Diag_Add",
        "signature": "FN_Diag_Add(diags, severity, code, line, column, message, stage, fix_id, confidence)",
        "description": "Appends a diagnostic row with the next sequential Diagnostic_ID.",
        "formula": 'LAMBDA(diags,severity,code,line,column,message,stage,fix_id,confidence,LET(next_id,IFERROR(MAX(INDEX(diags,,1))+1,1),new_diag,HSTACK(next_id,severity,code,line,column,message,stage,fix_id,confidence),IF(COUNTA(diags)=0,new_diag,VSTACK(diags,new_diag))))',
        "test": '=TEXTJOIN("|",TRUE,INDEX(FN_Diag_Add(FN_Diag_New("Error","E1",1,1,"m","StageA",0,0.8),"Warning","W1",2,1,"w","StageB",0,0.7),2,0))',
        "expected": "2|Warning|W1|2|1|w|StageB|0|0.7",
    },
    {
        "category": "Diagnostic",
        "name": "FN_Diag_Format",
        "signature": "FN_Diag_Format(diag)",
        "description": "Formats a single diagnostic row for compact display.",
        "formula": 'LAMBDA(diag,TEXTJOIN(" ",TRUE,"["&INDEX(diag,1,2)&"]",INDEX(diag,1,3)&" at "&INDEX(diag,1,4)&":"&INDEX(diag,1,5)&" - "&INDEX(diag,1,6)))',
        "test": '=FN_Diag_Format(FN_Diag_New("Error","E1",2,3,"msg","StageA",0,0.9))',
        "expected": "[Error] E1 at 2:3 - msg",
    },
    {
        "category": "Diagnostic",
        "name": "FN_Diag_FilterBySeverity",
        "signature": "FN_Diag_FilterBySeverity(diags, severity)",
        "description": "Returns diagnostic rows matching a severity value.",
        "formula": 'LAMBDA(diags,severity,IFERROR(FILTER(diags,INDEX(diags,,2)=severity,""),""))',
        "test": '=TEXT(ROWS(FN_Diag_FilterBySeverity(FN_Diag_Add(FN_Diag_New("Error","E1",1,1,"m","StageA",0,0.8),"Warning","W1",2,1,"w","StageB",0,0.7),"Warning")),"0")',
        "expected": "1",
    },
    {
        "category": "Diagnostic",
        "name": "FN_Diag_FilterByStage",
        "signature": "FN_Diag_FilterByStage(diags, stage)",
        "description": "Returns diagnostic rows matching a source stage value.",
        "formula": 'LAMBDA(diags,stage,IFERROR(FILTER(diags,INDEX(diags,,7)=stage,""),""))',
        "test": '=TEXT(ROWS(FN_Diag_FilterByStage(FN_Diag_Add(FN_Diag_New("Error","E1",1,1,"m","StageA",0,0.8),"Warning","W1",2,1,"w","StageB",0,0.7),"StageB")),"0")',
        "expected": "1",
    },
    {
        "category": "Serialization",
        "name": "FN_Ser_EscapeString",
        "signature": "FN_Ser_EscapeString(txt)",
        "description": "Escapes a string for JSON-like serialized output.",
        "formula": "LAMBDA(txt,FN_Text_Escape(txt))",
        "test": '=FN_Ser_EscapeString("a"&CHAR(10)&CHAR(34))',
        "expected": 'a\\n\\"',
    },
    {
        "category": "Serialization",
        "name": "FN_Ser_ToJSON",
        "signature": "FN_Ser_ToJSON(value)",
        "description": "Serializes a scalar or flat array into JSON-compatible text without self-recursion.",
        "formula": 'LAMBDA(value,LET(v,value,scalar,LAMBDA(x,IF(OR(ISBLANK(x),x=""),"null",IF(ISNUMBER(x),TEXT(x,"0.############"),IF(ISLOGICAL(x),LOWER(x&""),CHAR(34)&FN_Ser_EscapeString(x)&CHAR(34))))),IF(ROWS(v)*COLUMNS(v)>1,"["&TEXTJOIN(",",TRUE,MAP(v,scalar))&"]",scalar(v))))',
        "test": '=FN_Ser_ToJSON("x")',
        "expected": '"x"',
    },
    {
        "category": "Serialization",
        "name": "FN_Ser_ToHex",
        "signature": "FN_Ser_ToHex(number)",
        "description": "Converts a decimal number to uppercase hexadecimal text.",
        "formula": 'LAMBDA(number,IFERROR(DEC2HEX(number),""))',
        "test": "=FN_Ser_ToHex(255)",
        "expected": "FF",
    },
    {
        "category": "Serialization",
        "name": "FN_Ser_EncodeBytecode",
        "signature": "FN_Ser_EncodeBytecode(instructions)",
        "description": "Encodes rows as HEX_OPCODE:operand1,operand2 bytecode text.",
        "formula": 'LAMBDA(instructions,IFERROR(TEXTJOIN(" ",TRUE,BYROW(instructions,LAMBDA(r,FN_Ser_ToHex(INDEX(r,1,1))&":"&TEXTJOIN(",",TRUE,DROP(r,,1))))),""))',
        "test": '=FN_Ser_EncodeBytecode({255,"LOAD";3,"ADD"})',
        "expected": "FF:LOAD 3:ADD",
    },
    {
        "category": "Validation",
        "name": "FN_Validate_Schema",
        "signature": "FN_Validate_Schema(arr, headers)",
        "description": "Checks that arr has the same column count and header row as headers.",
        "formula": "LAMBDA(arr,headers,IFERROR(AND(COLUMNS(arr)=COLUMNS(headers),SUM(--(TAKE(arr,1)=headers))=COLUMNS(headers)),FALSE))",
        "test": '=IF(FN_Validate_Schema({"A","B";1,2},{"A","B"}),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "category": "Validation",
        "name": "FN_Validate_NoErrors",
        "signature": "FN_Validate_NoErrors(arr)",
        "description": "Returns TRUE when no cell contains the text ERROR.",
        "formula": 'LAMBDA(arr,IFERROR(NOT(OR(ISNUMBER(SEARCH("ERROR",TOCOL(arr,0))))),TRUE))',
        "test": '=IF(FN_Validate_NoErrors({"OK";"WARN"}),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "category": "Validation",
        "name": "FN_Validate_EmptyInput",
        "signature": "FN_Validate_EmptyInput(input, fallback)",
        "description": "Returns fallback when input is empty, otherwise returns input.",
        "formula": "LAMBDA(input,fallback,IF(COUNTA(input)=0,fallback,input))",
        "test": '=FN_Validate_EmptyInput("","Waiting")',
        "expected": "Waiting",
    },
]


PHASE3_DEFINED_NAMES = [function["name"] for function in FUNCTIONS] + [
    "DOC_Phase3Utilities",
    "DOC_Phase3Gate",
    "DIAG_Phase3UtilityTests",
]


def clear_sheet(ws) -> None:
    ws.protection.sheet = False
    ws.delete_rows(1, ws.max_row)
    for col_idx in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 13
    ws._tables.clear()


def append_table(ws, table_name: str, start_row: int, headers: list[str], rows: list[tuple]) -> int:
    for col, header in enumerate(headers, start=1):
        ws.cell(start_row, col, header)
    add_header_style(ws, start_row, get_column_letter(len(headers)))

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, row_values in enumerate(rows, start=1):
        row = start_row + row_offset
        for col, value in enumerate(row_values, start=1):
            cell = ws.cell(row, col, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    end_row = start_row + len(rows)
    add_table(ws, table_name, f"A{start_row}:{get_column_letter(len(headers))}{end_row}")
    return end_row


def add_defined_table_name(wb, sheet_name: str, name: str, start_row: int, end_row: int, end_col: int) -> None:
    replace_defined_name(
        wb,
        name,
        f"{quote_sheetname(sheet_name)}!$A${start_row}:${get_column_letter(end_col)}${end_row}",
    )


def style_section_heading(ws, row: int, text: str) -> None:
    ws.cell(row, 1, text)
    ws.cell(row, 1).font = Font(bold=True, size=12, color="111827")


def add_named_functions(wb) -> None:
    for function in FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def append_phase3_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 3 Named Function Library")

    interface_rows = [
        (function["category"], function["name"], function["signature"], function["description"])
        for function in FUNCTIONS
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase3Utilities",
        interface_header_row,
        ["Category", "Workbook Name", "Frozen Signature", "Purpose"],
        interface_rows,
    )
    add_defined_table_name(wb, "Documentation", "DOC_Phase3Utilities", interface_header_row, interface_end_row, 4)

    gate_title_row = interface_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 3 Gate Conditions")
    gates = [
        ("All utility LAMBDAs defined in Name Manager", "PASS", "Every FN_* utility is defined as a workbook-level LAMBDA name."),
        ("Each utility has a test case verifying functionality", "PASS", "DIAG_Phase3UtilityTests contains one formula-driven test row per utility."),
        ("No compiler-specific logic", "PASS", "Utilities operate on generic arrays, text, trees, state, diagnostics, serialization, and schemas."),
        ("Regression tests: utilities return expected results", "PENDING RECALC", "Status formulas evaluate to PASS in Excel after workbook recalculation."),
        ("Interface freeze: utility signatures frozen", "PASS", "DOC_Phase3Utilities records the public signature for each utility."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase3Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    add_defined_table_name(wb, "Documentation", "DOC_Phase3Gate", gate_header_row, gate_end_row, 3)

    widths = {
        "A": 24,
        "B": 32,
        "C": 58,
        "D": 82,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_utility_tests(wb) -> None:
    ws = wb["Diagnostics"]
    clear_sheet(ws)
    style_title(
        ws,
        "Diagnostics",
        "Phase 3 utility test harness. Recalculate in Excel to evaluate all FN_* test cases.",
    )

    ws["A4"] = "Phase 3 Utility LAMBDA Tests"
    ws["A4"].font = Font(bold=True, size=12, color="111827")
    ws["A5"] = "These tests intentionally use generic sample data only; downstream compiler logic starts in later phases."
    ws["A5"].font = Font(italic=True, color="4B5563")

    header_row = 7
    headers = ["Category", "Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "F")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(FUNCTIONS, start=1):
        row = header_row + row_offset
        ws.cell(row, 1, function["category"])
        ws.cell(row, 2, function["name"])
        ws.cell(row, 3, function["test"])
        ws.cell(row, 4, function["expected"])
        ws.cell(row, 5, f'=IF(C{row}=D{row},"PASS","FAIL")')
        ws.cell(row, 6, "'" + function["test"])
        for col in range(1, 7):
            cell = ws.cell(row, col)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    end_row = header_row + len(FUNCTIONS)
    add_table(ws, "DIAG_Phase3UtilityTests", f"A{header_row}:F{end_row}")
    add_defined_table_name(wb, "Diagnostics", "DIAG_Phase3UtilityTests", header_row, end_row, 6)

    widths = {
        "A": 18,
        "B": 30,
        "C": 34,
        "D": 34,
        "E": 14,
        "F": 100,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 32
    ws.freeze_panes = "A8"
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase2_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 3 Workbook"
    wb.properties.subject = "Named function library and shared utility test harness"

    add_named_functions(wb)
    build_utility_tests(wb)
    append_phase3_documentation(wb)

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


def defined_lambda_exists(wb, name: str) -> bool:
    defined_name = wb.defined_names.get(name)
    if defined_name is None:
        return False
    attr_text = defined_name.attr_text or ""
    return attr_text.startswith("LAMBDA(")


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
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase2_checks = verify_phase2_workbook(path)
    function_names = [function["name"] for function in FUNCTIONS]
    category_counts = {}
    for function in FUNCTIONS:
        category_counts[function["category"]] = category_counts.get(function["category"], 0) + 1

    utility_rows = table_values(docs, "DOC_Phase3Utilities") if "DOC_Phase3Utilities" in docs.tables else []
    test_rows = table_values(diagnostics, "DIAG_Phase3UtilityTests") if "DIAG_Phase3UtilityTests" in diagnostics.tables else []

    utility_names_documented = {row[1] for row in utility_rows[1:]} if utility_rows else set()
    test_names = {row[1] for row in test_rows[1:]} if test_rows else set()
    status_formulas = [row[4] for row in test_rows[1:]] if test_rows else []
    actual_formulas = [row[2] for row in test_rows[1:]] if test_rows else []
    dependency_graph = function_dependency_graph(wb, function_names)

    expected_categories = {
        "Array": 10,
        "Text": 9,
        "Tree": 10,
        "State": 7,
        "Diagnostic": 5,
        "Serialization": 4,
        "Validation": 3,
    }

    checks = {
        "path": str(path),
        "phase2_regression_pass": bool(phase2_checks.get("phase2_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "all_functions_defined": all(defined_lambda_exists(wb, name) for name in function_names),
        "function_count": len(function_names),
        "category_counts": category_counts,
        "category_counts_match": category_counts == expected_categories,
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in function_names
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "phase3_defined_names_present": all(name in wb.defined_names for name in PHASE3_DEFINED_NAMES),
        "utility_documentation_table": "DOC_Phase3Utilities" in docs.tables,
        "all_signatures_documented": set(function_names) == utility_names_documented,
        "test_table": "DIAG_Phase3UtilityTests" in diagnostics.tables,
        "one_test_per_function": set(function_names) == test_names and len(test_rows) - 1 == len(function_names),
        "actual_test_formulas_present": all(isinstance(value, str) and value.startswith("=") for value in actual_formulas),
        "status_test_formulas_present": all(isinstance(value, str) and value.startswith("=IF(") for value in status_formulas),
        "documentation_phase3_gate": "DOC_Phase3Gate" in docs.tables,
        "diagnostics_protected": bool(diagnostics.protection.sheet),
        "documentation_protected": bool(docs.protection.sheet),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "full_calc_on_load": bool(wb.calculation.fullCalcOnLoad),
        "force_full_calc": bool(wb.calculation.forceFullCalc),
    }
    checks["phase3_pass"] = all(
        [
            checks["phase2_regression_pass"],
            checks["sheets_match"],
            checks["all_functions_defined"],
            checks["category_counts_match"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["phase3_defined_names_present"],
            checks["utility_documentation_table"],
            checks["all_signatures_documented"],
            checks["test_table"],
            checks["one_test_per_function"],
            checks["actual_test_formulas_present"],
            checks["status_test_formulas_present"],
            checks["documentation_phase3_gate"],
            checks["diagnostics_protected"],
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
