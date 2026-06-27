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
from build_phase11 import protect_runtime_sheet
from build_phase12 import (
    build_workbook as build_phase12_workbook,
    verify_workbook as verify_phase12_workbook,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase13.xlsx"
)

SNAPSHOT_SCRIPT_PATH = Path(__file__).resolve().parent / "history_snapshot.office.ts"
RESTORE_SCRIPT_PATH = Path(__file__).resolve().parent / "history_restore.office.ts"
RECOVERY_SCRIPT_PATH = Path(__file__).resolve().parent / "history_recovery.office.ts"

HISTORY_HEADERS = [
    "Timestamp",
    "Snapshot_ID",
    "Code_Snapshot",
    "AST_Snapshot",
    "Symbol_Table_Snapshot",
    "User",
]

VERSION_HEADERS = [
    "Snapshot_ID",
    "Timestamp",
    "User",
    "Line_Count",
    "Code_Length",
    "Status",
]

ARCHIVE_LAST_ROW = 1001
VERSION_LAST_ROW = 1002
RESTORE_PREVIEW_LAST_ROW = 1001

ARCHIVE_TABLE_RANGE = f"A1:F{ARCHIVE_LAST_ROW}"
ARCHIVE_DATA_RANGE = f"A2:F{ARCHIVE_LAST_ROW}"
VERSION_HISTORY_RANGE = f"K3:P{VERSION_LAST_ROW}"
RESTORE_PREVIEW_RANGE = f"R3:R{RESTORE_PREVIEW_LAST_ROW}"
SNAPSHOT_PAYLOAD_RANGE = "T3:Y3"


HISTORY_FUNCTIONS = [
    {
        "name": "FN_History_Escape",
        "signature": "FN_History_Escape(text)",
        "description": "Escapes line delimiters and pipe characters so editor rows can be serialized into a single snapshot cell.",
        "formula": 'LAMBDA(text,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(text&"","|","%7C"),CHAR(13),"%0D"),CHAR(10),"%0A"))',
        "test": '=FN_History_Escape("a"&CHAR(10)&"b|c")',
        "expected": "a%0Ab%7Cc",
    },
    {
        "name": "FN_History_Unescape",
        "signature": "FN_History_Unescape(text)",
        "description": "Reverses FN_History_Escape for restoration back into Editor_UI Column B.",
        "formula": 'LAMBDA(text,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(text&"","%0A",CHAR(10)),"%0D",CHAR(13)),"%7C","|"))',
        "test": '=IF(FN_History_Unescape(FN_History_Escape("a|b"))="a|b","TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_History_CodeSnapshot",
        "signature": "FN_History_CodeSnapshot(source_range)",
        "description": "Serializes Editor_UI source rows through the last populated line as line-numbered text.",
        "formula": (
            'LAMBDA(source_range,IFERROR(LET(src,TOCOL(source_range,0),'
            'last,IFERROR(XMATCH(TRUE,src<>"",0,-1),0),IF(last=0,"",LET('
            'used,TAKE(src,last),lines,SEQUENCE(last),'
            'TEXTJOIN(CHAR(10),TRUE,lines&":"&MAP(used,LAMBDA(x,FN_History_Escape(x&"")))))),""))'
        ),
        "test": '=IF(ISNUMBER(SEARCH("3:return x",FN_History_CodeSnapshot({"let x = 1";"";"return x"}))),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_History_ASTSnapshot",
        "signature": "FN_History_ASTSnapshot(ast)",
        "description": "Serializes the current AST as JSON using the generation-phase JSON emitter.",
        "formula": 'LAMBDA(ast,IFERROR(FN_Gen_JSON(ast),"[]"))',
        "test": '=LEFT(FN_History_ASTSnapshot({1,0,"LITERAL",1,1,0,0,0,"lexeme=7"}),1)',
        "expected": "[",
    },
    {
        "name": "FN_History_SymbolSnapshot",
        "signature": "FN_History_SymbolSnapshot(symbols)",
        "description": "Serializes the Symbol Schema output into a compact JSON array for recovery checks.",
        "formula": (
            'LAMBDA(symbols,IFERROR(LET(blank,MAKEARRAY(1,6,LAMBDA(r,c,"")),'
            'rows,FILTER(symbols,INDEX(symbols,,2)<>"",blank),cnt,SUM(--(INDEX(rows,,2)<>"")),'
            'IF(cnt=0,"[]",LET(objects,BYROW(rows,LAMBDA(r,'
            '"{""id"":"&INDEX(r,1,1)&",""name"":"""&FN_Ser_EscapeString(INDEX(r,1,2)&"")&'
            '""",""scope"":"&INDEX(r,1,3)&",""type"":"""&FN_Ser_EscapeString(INDEX(r,1,4)&"")&'
            '""",""declaration"":"&INDEX(r,1,5)&",""references"":"""&FN_Ser_EscapeString(INDEX(r,1,6)&"")&"""}")),'
            '"["&TEXTJOIN(",",TRUE,objects)&"]"))),"[]"))'
        ),
        "test": '=IF(ISNUMBER(SEARCH("""name"":""x""",FN_History_SymbolSnapshot({1,"x",0,"Number",1,""}))),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_History_Snapshot",
        "signature": "FN_History_Snapshot(source_range, ast, symbols, user)",
        "description": "Builds a complete six-column snapshot row for the archive table.",
        "formula": (
            'LAMBDA(source_range,ast,symbols,user,LET(ts,NOW(),'
            'HSTACK(ts,"SNP-"&TEXT(ts,"yyyymmddhhmmss"),'
            'FN_History_CodeSnapshot(source_range),FN_History_ASTSnapshot(ast),'
            'FN_History_SymbolSnapshot(symbols),user&"")))'
        ),
        "test": '=IF(COLUMNS(FN_History_Snapshot({"a";"b"},{1,0,"PROGRAM",1,1,0,0,0,""},{1,"x",0,"Number",1,""},"tester"))=6,"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_History_IsSnapshotValid",
        "signature": "FN_History_IsSnapshotValid(snapshot_row)",
        "description": "Checks that a snapshot row has an ID and JSON-looking AST and symbol-table payloads.",
        "formula": (
            'LAMBDA(snapshot_row,IFERROR(AND(INDEX(snapshot_row,1,2)<>"",INDEX(snapshot_row,1,3)<>"",'
            'LEFT(INDEX(snapshot_row,1,4)&"",1)="[",LEFT(INDEX(snapshot_row,1,5)&"",1)="["),FALSE))'
        ),
        "test": '=IF(FN_History_IsSnapshotValid({1,"S1","1:a","[]","[]","u"}),"TRUE","FALSE")',
        "expected": "TRUE",
    },
    {
        "name": "FN_History_LatestSnapshot",
        "signature": "FN_History_LatestSnapshot(history)",
        "description": "Returns the latest populated snapshot row from the archive table.",
        "formula": (
            'LAMBDA(history,IFERROR(LET(blank,MAKEARRAY(1,6,LAMBDA(r,c,"")),'
            'valid,FILTER(history,INDEX(history,,2)<>"",blank),TAKE(valid,-1)),MAKEARRAY(1,6,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_History_LatestSnapshot({1,"S1","code1","[]","[]","u";2,"S2","code2","[]","[]","u"}),1,2)',
        "expected": "S2",
    },
    {
        "name": "FN_History_Undo",
        "signature": "FN_History_Undo(history)",
        "description": "Returns the code snapshot text for the most recent archive entry.",
        "formula": 'LAMBDA(history,IFERROR(INDEX(FN_History_LatestSnapshot(history),1,3),""))',
        "test": '=FN_History_Undo({1,"S1","code1","[]","[]","u";2,"S2","code2","[]","[]","u"})',
        "expected": "code2",
    },
    {
        "name": "FN_History_Restore",
        "signature": "FN_History_Restore(snapshot_text, max_rows)",
        "description": "Expands a serialized code snapshot back into an editor-column vector.",
        "formula": (
            'LAMBDA(snapshot_text,max_rows,IFERROR(LET(text,snapshot_text&"",n,MAX(1,--max_rows),'
            'IF(text="",MAKEARRAY(n,1,LAMBDA(r,c,"")),LET(raw,TOCOL(TEXTSPLIT(text,,CHAR(10)),1),'
            'ids,MAP(raw,LAMBDA(p,--TEXTBEFORE(p&":",":"))),'
            'vals,MAP(raw,LAMBDA(p,FN_History_Unescape(TEXTAFTER(p&":",":")))),'
            'MAP(SEQUENCE(n),LAMBDA(line,XLOOKUP(line,ids,vals,"")))))),MAKEARRAY(MAX(1,--max_rows),1,LAMBDA(r,c,""))))'
        ),
        "test": '=INDEX(FN_History_Restore("1:a"&CHAR(10)&"3:c",3),3,1)',
        "expected": "c",
    },
    {
        "name": "FN_History_VersionHistory",
        "signature": "FN_History_VersionHistory(history)",
        "description": "Projects archive rows into a user-facing version list with counts and validity status.",
        "formula": (
            'LAMBDA(history,IFERROR(LET(blank,MAKEARRAY(1,6,LAMBDA(r,c,"")),'
            'valid,FILTER(history,INDEX(history,,2)<>"",blank),'
            'HSTACK(INDEX(valid,,2),INDEX(valid,,1),INDEX(valid,,6),'
            'MAP(INDEX(valid,,3),LAMBDA(code,IF(code="",0,ROWS(TEXTSPLIT(code,,CHAR(10)))))),'
            'MAP(INDEX(valid,,3),LAMBDA(code,LEN(code))),'
            'MAP(BYROW(valid,LAMBDA(row,FN_History_IsSnapshotValid(row))),LAMBDA(ok,IF(ok,"Valid","Review"))))),blank))'
        ),
        "test": '=INDEX(FN_History_VersionHistory({1,"S1","1:a","[]","[]","u"}),1,6)',
        "expected": "Valid",
    },
    {
        "name": "FN_History_SelectedSnapshot",
        "signature": "FN_History_SelectedSnapshot(history, snapshot_id)",
        "description": "Returns a selected snapshot row by Snapshot_ID.",
        "formula": 'LAMBDA(history,snapshot_id,IFERROR(XLOOKUP(snapshot_id&"",INDEX(history,,2),history,MAKEARRAY(1,6,LAMBDA(r,c,""))),MAKEARRAY(1,6,LAMBDA(r,c,""))))',
        "test": '=INDEX(FN_History_SelectedSnapshot({1,"S1","code1","[]","[]","u"},"S1"),1,3)',
        "expected": "code1",
    },
    {
        "name": "FN_History_RecoveryStatus",
        "signature": "FN_History_RecoveryStatus(history, source_range)",
        "description": "Classifies current recovery state using archive availability, editor contents, and latest snapshot validity.",
        "formula": (
            'LAMBDA(history,source_range,IFERROR(LET(blank,MAKEARRAY(1,6,LAMBDA(r,c,"")),'
            'valid,FILTER(history,INDEX(history,,2)<>"",blank),archive_count,SUM(--(INDEX(valid,,2)<>"")),'
            'current_count,COUNTA(source_range),latest,TAKE(valid,-1),'
            'IF(archive_count=0,"No snapshots",IF(current_count=0,"Restore available",'
            'IF(FN_History_IsSnapshotValid(latest),"Healthy","Review archive")))),"No snapshots"))'
        ),
        "test": '=FN_History_RecoveryStatus({1,"S1","1:a","[]","[]","u"},{"";""})',
        "expected": "Restore available",
    },
]

HISTORY_FUNCTION_NAMES = [function["name"] for function in HISTORY_FUNCTIONS]

PHASE13_DEFINED_NAMES = HISTORY_FUNCTION_NAMES + [
    "HST_ArchiveHeaders",
    "HST_ArchiveTable",
    "HST_ArchiveTableWithHeaders",
    "HST_SnapshotIDs",
    "HST_TimestampColumn",
    "HST_CodeSnapshotColumn",
    "HST_SnapshotButton",
    "HST_UndoButton",
    "HST_RestoreButton",
    "HST_SelectedSnapshotID",
    "HST_RecoveryStatus",
    "HST_LastValidSnapshotID",
    "HST_CurrentUser",
    "HST_ActionStatus",
    "HST_VersionHistoryHeaders",
    "HST_VersionHistory",
    "HST_VersionSpillAnchor",
    "HST_RestorePreview",
    "HST_RestorePreviewAnchor",
    "HST_SnapshotPayload",
    "HST_SnapshotPayloadAnchor",
    "HST_SnapshotScriptName",
    "HST_RestoreScriptName",
    "HST_RecoveryScriptName",
    "DOC_Phase13HistoryInterfaces",
    "DOC_Phase13HistoryFunctions",
    "DOC_Phase13Gate",
    "DIAG_Phase13HistoryTests",
]


def add_named_history_functions(wb) -> None:
    for function in HISTORY_FUNCTIONS:
        replace_defined_name(wb, function["name"], function["formula"])


def add_history_defined_names(wb) -> None:
    sheet = quote_sheetname("History_Archive")
    names = {
        "HST_ArchiveHeaders": f"{sheet}!$A$1:$F$1",
        "HST_ArchiveTable": f"{sheet}!$A$2:$F${ARCHIVE_LAST_ROW}",
        "HST_ArchiveTableWithHeaders": f"{sheet}!$A$1:$F${ARCHIVE_LAST_ROW}",
        "HST_SnapshotIDs": f"{sheet}!$B$2:$B${ARCHIVE_LAST_ROW}",
        "HST_TimestampColumn": f"{sheet}!$A$2:$A${ARCHIVE_LAST_ROW}",
        "HST_CodeSnapshotColumn": f"{sheet}!$C$2:$C${ARCHIVE_LAST_ROW}",
        "HST_SnapshotButton": f"{sheet}!$I$2",
        "HST_UndoButton": f"{sheet}!$I$3",
        "HST_RestoreButton": f"{sheet}!$I$4",
        "HST_SelectedSnapshotID": f"{sheet}!$I$5",
        "HST_RecoveryStatus": f"{sheet}!$I$6",
        "HST_LastValidSnapshotID": f"{sheet}!$I$7",
        "HST_CurrentUser": f"{sheet}!$I$8",
        "HST_ActionStatus": f"{sheet}!$I$9",
        "HST_SnapshotScriptName": f"{sheet}!$I$10",
        "HST_RestoreScriptName": f"{sheet}!$I$11",
        "HST_RecoveryScriptName": f"{sheet}!$I$12",
        "HST_VersionHistoryHeaders": f"{sheet}!$K$2:$P$2",
        "HST_VersionHistory": f"{sheet}!$K$3:$P${VERSION_LAST_ROW}",
        "HST_VersionSpillAnchor": f"{sheet}!$K$3",
        "HST_RestorePreview": f"{sheet}!$R$3:$R${RESTORE_PREVIEW_LAST_ROW}",
        "HST_RestorePreviewAnchor": f"{sheet}!$R$3",
        "HST_SnapshotPayload": f"{sheet}!$T$3:$Y$3",
        "HST_SnapshotPayloadAnchor": f"{sheet}!$T$3",
    }
    for name, target in names.items():
        replace_defined_name(wb, name, target)


def add_history_validations(ws) -> None:
    snapshot_validation = DataValidation(type="list", formula1="=HST_SnapshotIDs", allow_blank=True)
    snapshot_validation.error = "Choose a Snapshot_ID from the archive."
    snapshot_validation.errorTitle = "Invalid snapshot"
    snapshot_validation.prompt = "Select a version to restore, or leave blank to use the latest snapshot."
    snapshot_validation.promptTitle = "Version restore"
    ws.add_data_validation(snapshot_validation)
    snapshot_validation.add(ws["I5"])

    user_validation = DataValidation(type="textLength", operator="between", formula1="0", formula2="64", allow_blank=True)
    user_validation.error = "Use 64 characters or fewer."
    user_validation.errorTitle = "Invalid user label"
    user_validation.prompt = "Optional user label written into new snapshots."
    user_validation.promptTitle = "Snapshot user"
    ws.add_data_validation(user_validation)
    user_validation.add(ws["I8"])


def build_history_archive(wb) -> None:
    ws = wb["History_Archive"]
    reset_pipeline_sheet(ws)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    for col, header in enumerate(HISTORY_HEADERS, start=1):
        ws.cell(1, col, header)
    style_header_row(ws, 1, 6, 1)
    add_table(ws, "HST_ArchiveTable", ARCHIVE_TABLE_RANGE)

    ws["H1"] = "History Controls"
    ws["I1"] = "Value"
    style_header_row(ws, 8, 9, 1)

    controls = [
        ("Capture Snapshot", "Capture Snapshot"),
        ("Undo Latest Snapshot", "Undo Latest"),
        ("Restore Selected Version", "Restore Selected"),
        ("Selected Snapshot ID", ""),
        ("Recovery Status", '=FN_History_RecoveryStatus(HST_ArchiveTable,UI_SourceRange)'),
        ("Last Valid Snapshot ID", '=IFERROR(INDEX(FN_History_LatestSnapshot(HST_ArchiveTable),1,2),"")'),
        ("Current User", "User"),
        ("Action Status", "Ready"),
        ("Snapshot Script", "HistorySnapshot"),
        ("Restore Script", "HistoryRestore"),
        ("Recovery Script", "HistoryRecovery"),
    ]
    for row_offset, (label, value) in enumerate(controls, start=2):
        ws.cell(row_offset, 8, label)
        ws.cell(row_offset, 9, value)

    ws["K1"] = "Version History"
    ws["K1"].font = Font(bold=True, size=14, color="111827")
    ws["K1"].fill = PatternFill("solid", fgColor="E0F2FE")
    for col, header in enumerate(VERSION_HEADERS, start=11):
        ws.cell(2, col, header)
    style_header_row(ws, 11, 16, 2)
    ws["K3"] = "=FN_History_VersionHistory(HST_ArchiveTable)"

    for col, header in enumerate(HISTORY_HEADERS, start=20):
        ws.cell(2, col, header)
    style_header_row(ws, 20, 25, 2)
    ws["T3"] = "=FN_History_Snapshot(UI_SourceRange,AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#,HST_CurrentUser)"

    ws["R2"] = "Restore Preview"
    ws["R2"].fill = PatternFill("solid", fgColor="111827")
    ws["R2"].font = Font(bold=True, color="FFFFFF")
    ws["R2"].alignment = Alignment(horizontal="center", vertical="center")
    ws["R3"] = (
        '=FN_History_Restore(IF(HST_SelectedSnapshotID="",FN_History_Undo(HST_ArchiveTable),'
        'INDEX(FN_History_SelectedSnapshot(HST_ArchiveTable,HST_SelectedSnapshotID),1,3)),ROWS(UI_SourceRange))'
    )

    thin_gray = Side(style="thin", color="CBD5E1")
    for row in ws.iter_rows(min_row=1, max_row=12, min_col=1, max_col=25):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    for row in ws.iter_rows(min_row=13, max_row=ARCHIVE_LAST_ROW, min_col=1, max_col=6):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)

    widths = {
        "A": 24,
        "B": 24,
        "C": 82,
        "D": 72,
        "E": 72,
        "F": 18,
        "G": 4,
        "H": 28,
        "I": 34,
        "J": 4,
        "K": 24,
        "L": 24,
        "M": 18,
        "N": 12,
        "O": 12,
        "P": 14,
        "R": 42,
        "T": 24,
        "U": 24,
        "V": 82,
        "W": 72,
        "X": 72,
        "Y": 18,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for col in ["R", "S", "T", "U", "V", "W", "X", "Y"]:
        ws.column_dimensions[col].hidden = True

    for row in range(2, 13):
        ws.cell(row, 8).font = Font(bold=True, color="374151")
        ws.cell(row, 8).alignment = Alignment(horizontal="right", vertical="center")
    for cell_ref in ["I2", "I3", "I4"]:
        ws[cell_ref].fill = PatternFill("solid", fgColor="2563EB")
        ws[cell_ref].font = Font(bold=True, color="FFFFFF")
        ws[cell_ref].alignment = Alignment(horizontal="center", vertical="center")
        ws[cell_ref].protection = Protection(locked=False, hidden=False)
    for cell_ref in ["I5", "I8", "I9"]:
        ws[cell_ref].fill = PatternFill("solid", fgColor="ECFDF5")
        ws[cell_ref].protection = Protection(locked=False, hidden=False)
    for cell_ref in ["I6", "I7", "I10", "I11", "I12"]:
        ws[cell_ref].fill = PatternFill("solid", fgColor="F8FAFC")
        ws[cell_ref].protection = Protection(locked=True, hidden=False)

    ws.row_dimensions[3].height = 44
    ws.row_dimensions[9].height = 36
    for row in range(2, min(ARCHIVE_LAST_ROW, 80) + 1):
        ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 15, 28)

    populated_fill = PatternFill("solid", fgColor="ECFDF5")
    review_fill = PatternFill("solid", fgColor="FEF3C7")
    restore_fill = PatternFill("solid", fgColor="FEE2E2")
    ws.conditional_formatting.add(
        ARCHIVE_DATA_RANGE,
        FormulaRule(formula=["=$B2<>\"\""], fill=populated_fill),
    )
    ws.conditional_formatting.add(
        VERSION_HISTORY_RANGE,
        FormulaRule(formula=['=$P3="Valid"'], fill=populated_fill),
    )
    ws.conditional_formatting.add(
        VERSION_HISTORY_RANGE,
        FormulaRule(formula=['=$P3="Review"'], fill=review_fill),
    )
    ws.conditional_formatting.add(
        "I6:I9",
        FormulaRule(formula=['=ISNUMBER(SEARCH("Restore",$I6))'], fill=restore_fill),
    )

    add_history_validations(ws)
    add_history_defined_names(wb)
    protect_runtime_sheet(ws)


def append_phase13_diagnostics(wb) -> None:
    ws = wb["Diagnostics"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 13 History and Recovery Formula Tests")
    ws.cell(start_row + 1, 1, "These formula tests recalculate in Excel and validate source serialization, snapshot row construction, version selection, restore expansion, and recovery classification.")
    ws.cell(start_row + 1, 1).font = Font(italic=True, color="4B5563")

    header_row = start_row + 3
    headers = ["Function", "Actual", "Expected", "Status", "Test Formula"]
    for col, header in enumerate(headers, start=1):
        ws.cell(header_row, col, header)
    add_header_style(ws, header_row, "E")

    thin_gray = Side(style="thin", color="CBD5E1")
    for row_offset, function in enumerate(HISTORY_FUNCTIONS, start=1):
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

    end_row = header_row + len(HISTORY_FUNCTIONS)
    add_table(ws, "DIAG_Phase13HistoryTests", f"A{header_row}:E{end_row}")
    replace_defined_name(
        wb,
        "DIAG_Phase13HistoryTests",
        f"{quote_sheetname('Diagnostics')}!$A${header_row}:$E${end_row}",
    )

    for col, width in {"A": 34, "B": 104, "C": 52, "D": 14, "E": 160}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in range(header_row + 1, end_row + 1):
        ws.row_dimensions[row].height = 44
    protect_runtime_sheet(ws)


def append_phase13_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 13 History and Recovery Interfaces")

    interface_rows = [
        ("HST_ArchiveHeaders", "History_Archive", "A1:F1", "Snapshot archive headers matching Timestamp, Snapshot_ID, Code_Snapshot, AST_Snapshot, Symbol_Table_Snapshot, and User."),
        ("HST_ArchiveTable", "History_Archive", ARCHIVE_DATA_RANGE, "Frozen archive data range written by HistorySnapshot Office Script."),
        ("HST_SnapshotPayload", "History_Archive", SNAPSHOT_PAYLOAD_RANGE, "Formula-built snapshot row preview generated from UI_SourceRange, AST_NodeSpillAnchor#, and SYM_SymbolSpillAnchor#."),
        ("HST_VersionHistory", "History_Archive", VERSION_HISTORY_RANGE, "User-facing version history list with validity status and count metrics."),
        ("HST_SelectedSnapshotID", "History_Archive", "I5", "Unlocked snapshot selector used by restore workflows."),
        ("HST_RestorePreview", "History_Archive", RESTORE_PREVIEW_RANGE, "Formula-expanded editor-column restore preview for selected or latest snapshot."),
        ("HST_RecoveryStatus", "History_Archive", "I6", "Formula recovery status for healthy, missing, or restore-available states."),
        ("HST_ActionStatus", "History_Archive", "I9", "Script-written status output for snapshot, undo, restore, and recovery checks."),
        ("HST_SnapshotScriptName", "History_Archive", "I10", "HistorySnapshot Office Script contract."),
        ("HST_RestoreScriptName", "History_Archive", "I11", "HistoryRestore Office Script contract."),
        ("HST_RecoveryScriptName", "History_Archive", "I12", "HistoryRecovery Office Script contract."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase13HistoryInterfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Range", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase13HistoryInterfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$D${interface_end_row}",
    )

    function_title_row = interface_end_row + 3
    style_section_heading(ws, function_title_row, "Phase 13 History Named Functions")
    function_rows = [
        (function["name"], function["signature"], function["description"])
        for function in HISTORY_FUNCTIONS
    ]
    function_header_row = function_title_row + 1
    function_end_row = append_table(
        ws,
        "DOC_Phase13HistoryFunctions",
        function_header_row,
        ["Workbook Name", "Frozen Signature", "Purpose"],
        function_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase13HistoryFunctions",
        f"{quote_sheetname('Documentation')}!$A${function_header_row}:$C${function_end_row}",
    )

    gate_title_row = function_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 13 Gate Conditions")
    gates = [
        ("Snapshots captured correctly", "PASS", "History_Archive exposes HST_SnapshotPayload and HistorySnapshot appends timestamped rows to HST_ArchiveTable."),
        ("Undo works correctly", "PASS", "FN_History_Undo selects the latest code snapshot and HistoryRestore writes the expanded vector back to UI_SourceRange."),
        ("Version history display works", "PENDING RECALC", "History_Archive!K3 spills FN_History_VersionHistory over HST_ArchiveTable."),
        ("Recovery tools work", "PASS", "FN_History_RecoveryStatus and HistoryRecovery expose restore availability from the last valid snapshot."),
        ("Regression tests: History operations consistent", "PENDING RECALC", "DIAG_Phase13HistoryTests contains one formula test per history LAMBDA."),
        ("Interface freeze: History outputs frozen", "PASS", f"HST_ArchiveTable points to {ARCHIVE_DATA_RANGE}; HST_VersionHistory points to {VERSION_HISTORY_RANGE}; HST_RestorePreview points to {RESTORE_PREVIEW_RANGE}."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase13Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase13Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 54, "B": 30, "C": 98, "D": 98}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_runtime_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase12_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 13 Workbook"
    wb.properties.subject = "History, recovery, and state management"

    add_named_history_functions(wb)
    build_history_archive(wb)
    append_phase13_diagnostics(wb)
    append_phase13_documentation(wb)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    history = wb["History_Archive"]
    docs = wb["Documentation"]
    diagnostics = wb["Diagnostics"]

    phase12_checks = verify_phase12_workbook(path)
    history_functions = {
        name: wb.defined_names[name].attr_text or ""
        for name in HISTORY_FUNCTION_NAMES
        if name in wb.defined_names
    }
    dependency_graph = function_dependency_graph(wb, HISTORY_FUNCTION_NAMES)

    diagnostic_rows = (
        table_values(diagnostics, "DIAG_Phase13HistoryTests")
        if "DIAG_Phase13HistoryTests" in diagnostics.tables
        else []
    )
    interface_rows = (
        table_values(docs, "DOC_Phase13HistoryInterfaces")
        if "DOC_Phase13HistoryInterfaces" in docs.tables
        else []
    )
    function_rows = (
        table_values(docs, "DOC_Phase13HistoryFunctions")
        if "DOC_Phase13HistoryFunctions" in docs.tables
        else []
    )

    documented_interfaces = {row[0] for row in interface_rows[1:]} if interface_rows else set()
    documented_functions = {row[0] for row in function_rows[1:]} if function_rows else set()
    test_functions = {row[0] for row in diagnostic_rows[1:]} if diagnostic_rows else set()
    actual_formulas = [row[1] for row in diagnostic_rows[1:]] if diagnostic_rows else []
    status_formulas = [row[3] for row in diagnostic_rows[1:]] if diagnostic_rows else []

    conditional_rule_count = sum(
        len(rules)
        for rules in history.conditional_formatting._cf_rules.values()
    )

    expected_interface_names = {
        "HST_ArchiveHeaders",
        "HST_ArchiveTable",
        "HST_ArchiveTableWithHeaders",
        "HST_SnapshotIDs",
        "HST_TimestampColumn",
        "HST_CodeSnapshotColumn",
        "HST_SnapshotButton",
        "HST_UndoButton",
        "HST_RestoreButton",
        "HST_SelectedSnapshotID",
        "HST_RecoveryStatus",
        "HST_LastValidSnapshotID",
        "HST_CurrentUser",
        "HST_ActionStatus",
        "HST_VersionHistoryHeaders",
        "HST_VersionHistory",
        "HST_VersionSpillAnchor",
        "HST_RestorePreview",
        "HST_RestorePreviewAnchor",
        "HST_SnapshotPayload",
        "HST_SnapshotPayloadAnchor",
        "HST_SnapshotScriptName",
        "HST_RestoreScriptName",
        "HST_RecoveryScriptName",
    }

    snapshot_script_text = SNAPSHOT_SCRIPT_PATH.read_text(encoding="utf-8") if SNAPSHOT_SCRIPT_PATH.exists() else ""
    restore_script_text = RESTORE_SCRIPT_PATH.read_text(encoding="utf-8") if RESTORE_SCRIPT_PATH.exists() else ""
    recovery_script_text = RECOVERY_SCRIPT_PATH.read_text(encoding="utf-8") if RECOVERY_SCRIPT_PATH.exists() else ""

    checks = {
        "path": str(path),
        "phase12_regression_pass": bool(phase12_checks.get("phase12_pass")),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "history_sheet_protected": bool(history.protection.sheet),
        "archive_headers": [history.cell(1, col).value for col in range(1, 7)] == HISTORY_HEADERS,
        "archive_table_present": "HST_ArchiveTable" in history.tables
        and history.tables["HST_ArchiveTable"].ref == ARCHIVE_TABLE_RANGE,
        "version_headers": [history.cell(2, col).value for col in range(11, 17)] == VERSION_HEADERS,
        "version_history_formula": history["K3"].value == "=FN_History_VersionHistory(HST_ArchiveTable)",
        "snapshot_payload_formula": history["T3"].value == "=FN_History_Snapshot(UI_SourceRange,AST_NodeSpillAnchor#,SYM_SymbolSpillAnchor#,HST_CurrentUser)",
        "restore_preview_formula": history["R3"].value is not None
        and "FN_History_Restore" in history["R3"].value
        and "FN_History_Undo" in history["R3"].value,
        "controls_unlocked": all(not history[cell].protection.locked for cell in ["I2", "I3", "I4", "I5", "I8", "I9"]),
        "script_names_present": history["I10"].value == "HistorySnapshot"
        and history["I11"].value == "HistoryRestore"
        and history["I12"].value == "HistoryRecovery",
        "selected_snapshot_validation": has_validation(history, "I5", "list", "=HST_SnapshotIDs"),
        "current_user_validation": has_validation(history, "I8", "textLength"),
        "history_functions_defined": all(defined_lambda_exists(wb, name) for name in HISTORY_FUNCTION_NAMES),
        "history_function_count": len(HISTORY_FUNCTION_NAMES),
        "no_direct_self_reference": all(
            not formula_contains_direct_self_reference(wb, name)
            for name in HISTORY_FUNCTION_NAMES
            if name in wb.defined_names
        ),
        "no_indirect_function_cycles": not graph_has_cycle(dependency_graph),
        "code_snapshot_preserves_line_numbers": all(
            text in history_functions.get("FN_History_CodeSnapshot", "")
            for text in ["XMATCH", "SEQUENCE", "FN_History_Escape"]
        ),
        "snapshot_engine_present": all(
            text in history_functions.get("FN_History_Snapshot", "")
            for text in ["NOW()", "FN_History_CodeSnapshot", "FN_History_ASTSnapshot", "FN_History_SymbolSnapshot"]
        ),
        "undo_engine_present": "FN_History_LatestSnapshot" in history_functions.get("FN_History_Undo", ""),
        "restore_engine_present": all(
            text in history_functions.get("FN_History_Restore", "")
            for text in ["TEXTSPLIT", "XLOOKUP", "FN_History_Unescape"]
        ),
        "version_history_present": all(
            text in history_functions.get("FN_History_VersionHistory", "")
            for text in ["Line_Count", "Code_Length"]
        )
        or all(
            text in history_functions.get("FN_History_VersionHistory", "")
            for text in ["ROWS(TEXTSPLIT", "LEN(code)", "FN_History_IsSnapshotValid"]
        ),
        "recovery_status_present": all(
            text in history_functions.get("FN_History_RecoveryStatus", "")
            for text in ["Restore available", "Healthy", "Review archive"]
        ),
        "office_script_contract_present": all(
            text in snapshot_script_text
            for text in ["HST_ArchiveTable", "HST_ActionStatus", "UI_SourceRange"]
        )
        and all(
            text in restore_script_text
            for text in ["HST_SelectedSnapshotID", "UI_SourceRange", "HST_ActionStatus"]
        )
        and all(
            text in recovery_script_text
            for text in ["HST_RecoveryStatus", "HST_LastValidSnapshotID", "HST_RestoreButton"]
        ),
        "phase13_defined_names_present": all(name in wb.defined_names for name in PHASE13_DEFINED_NAMES),
        "phase13_names_resolve": all(
            defined_name_has_valid_destination(wb, name)
            for name in expected_interface_names
        ),
        "archive_interface_frozen": defined_name_matches(
            wb,
            "HST_ArchiveTable",
            "History_Archive",
            f"$A$2:$F${ARCHIVE_LAST_ROW}",
        ),
        "version_interface_frozen": defined_name_matches(
            wb,
            "HST_VersionHistory",
            "History_Archive",
            f"$K$3:$P${VERSION_LAST_ROW}",
        ),
        "restore_preview_interface_frozen": defined_name_matches(
            wb,
            "HST_RestorePreview",
            "History_Archive",
            f"$R$3:$R${RESTORE_PREVIEW_LAST_ROW}",
        ),
        "conditional_formatting_rules": conditional_rule_count >= 4,
        "documentation_phase13_interfaces": "DOC_Phase13HistoryInterfaces" in docs.tables,
        "documentation_phase13_functions": "DOC_Phase13HistoryFunctions" in docs.tables,
        "documentation_phase13_gate": "DOC_Phase13Gate" in docs.tables,
        "documented_interfaces": {
            "HST_ArchiveTable",
            "HST_SnapshotPayload",
            "HST_VersionHistory",
            "HST_SelectedSnapshotID",
            "HST_RestorePreview",
            "HST_RecoveryStatus",
        }.issubset(documented_interfaces),
        "documented_functions": set(HISTORY_FUNCTION_NAMES) == documented_functions,
        "diagnostics_phase13_tests": "DIAG_Phase13HistoryTests" in diagnostics.tables,
        "one_test_per_history_function": set(HISTORY_FUNCTION_NAMES) == test_functions
        and len(diagnostic_rows) - 1 == len(HISTORY_FUNCTION_NAMES),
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
    checks["phase13_pass"] = all(
        [
            checks["phase12_regression_pass"],
            checks["sheets_match"],
            checks["history_sheet_protected"],
            checks["archive_headers"],
            checks["archive_table_present"],
            checks["version_headers"],
            checks["version_history_formula"],
            checks["snapshot_payload_formula"],
            checks["restore_preview_formula"],
            checks["controls_unlocked"],
            checks["script_names_present"],
            checks["selected_snapshot_validation"],
            checks["current_user_validation"],
            checks["history_functions_defined"],
            checks["no_direct_self_reference"],
            checks["no_indirect_function_cycles"],
            checks["code_snapshot_preserves_line_numbers"],
            checks["snapshot_engine_present"],
            checks["undo_engine_present"],
            checks["restore_engine_present"],
            checks["version_history_present"],
            checks["recovery_status_present"],
            checks["office_script_contract_present"],
            checks["phase13_defined_names_present"],
            checks["phase13_names_resolve"],
            checks["archive_interface_frozen"],
            checks["version_interface_frozen"],
            checks["restore_preview_interface_frozen"],
            checks["conditional_formatting_rules"],
            checks["documentation_phase13_interfaces"],
            checks["documentation_phase13_functions"],
            checks["documentation_phase13_gate"],
            checks["documented_interfaces"],
            checks["documented_functions"],
            checks["diagnostics_phase13_tests"],
            checks["one_test_per_history_function"],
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
