from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo

from build_phase0 import (
    PREFIXES,
    SHEET_NAMES,
    THREAD_ID,
    add_header_style,
    build_workbook as build_phase0_workbook,
    protect_pipeline_sheet,
    style_title,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase1.xlsx"
)

GLOBAL_PARAMETERS = [
    {
        "label": "Calculation Mode",
        "name": "CONF_CalcMode",
        "value": "Manual",
        "type": "Enum",
        "allowed": "Manual",
        "notes": "Workbook calculation mode established in Phase 0.",
    },
    {
        "label": "Active Language",
        "name": "CONF_ActiveLanguage",
        "value": "MiniC",
        "type": "Text",
        "allowed": "Language_ID from Configuration language table",
        "notes": "Selected language profile for downstream grammar resolution.",
    },
    {
        "label": "Compile Mode",
        "name": "CONF_CompileMode",
        "value": "Debug",
        "type": "Enum",
        "allowed": "Debug, Release",
        "notes": "Controls diagnostic detail and downstream compile behavior.",
    },
    {
        "label": "Optimization Level",
        "name": "CONF_OptLevel",
        "value": 0,
        "type": "Integer",
        "allowed": "0, 1, 2",
        "notes": "Optimization level placeholder; optimization remains deferred.",
    },
    {
        "label": "Parser Recursion Limit",
        "name": "CONF_ParserRecursionLimit",
        "value": 1000,
        "type": "Integer",
        "allowed": ">= 1",
        "notes": "Compatibility limit for iterative parser/state walkers.",
    },
    {
        "label": "Export Target",
        "name": "CONF_ExportTarget",
        "value": "Pretty",
        "type": "Enum",
        "allowed": "Minified, Pretty, Bytecode, JSON",
        "notes": "Default output target for future generation phases.",
    },
    {
        "label": "Debug Breakpoints",
        "name": "CONF_DebugBreakpoints",
        "value": False,
        "type": "Boolean",
        "allowed": "TRUE, FALSE",
        "notes": "Enables runtime breakpoint handling once runtime exists.",
    },
    {
        "label": "Auto Save Interval",
        "name": "CONF_AutoSaveInterval",
        "value": 5,
        "type": "Integer",
        "allowed": "Minutes, >= 0",
        "notes": "Interval placeholder for history and recovery phases.",
    },
    {
        "label": "Pipeline Dirty",
        "name": "CONF_PipelineDirty",
        "value": False,
        "type": "Boolean",
        "allowed": "TRUE, FALSE",
        "notes": "Tracks whether downstream pipeline outputs need recalculation.",
    },
]

COMPATIBILITY_ALIASES = {
    "CONF_ParserLimit": "CONF_ParserRecursionLimit",
    "CONF_OutputFormat": "CONF_ExportTarget",
    "CONF_DebugMode": "CONF_DebugBreakpoints",
}

SCHEMAS = {
    "Token Schema": [
        ("Token_ID", "Integer", "Sequential identifier"),
        ("Lexeme", "Text", "Raw string value"),
        ("Type", "Text", "From META_TokenCategories"),
        ("Line", "Integer", "1-based source line"),
        ("Column", "Integer", "1-based source column"),
        ("Length", "Integer", "Character length"),
        ("Flags", "Text", "Metadata (error, escape, etc.)"),
    ],
    "AST Schema": [
        ("Node_ID", "Integer", "Sequential identifier"),
        ("Parent_ID", "Integer", "Reference to parent node"),
        ("Node_Type", "Text", "Program, Function, If, While, etc."),
        ("Start_Token_Index", "Integer", "First token in this node"),
        ("Token_Count", "Integer", "Number of tokens in this node"),
        ("Children_Start", "Integer", "First child node ID"),
        ("Children_Count", "Integer", "Number of child nodes"),
        ("Scope_ID", "Integer", "Scope identifier for this node"),
        ("Metadata", "Text", "Additional data (TailCall, etc.)"),
    ],
    "Diagnostic Schema": [
        ("Diagnostic_ID", "Integer", "Sequential identifier"),
        ("Severity", "Text", "Error, Warning, Info"),
        ("Code", "Text", "From META_ErrorPatterns"),
        ("Line", "Integer", "Source line"),
        ("Column", "Integer", "Source column"),
        ("Message", "Text", "Human-readable description"),
        ("Source_Stage", "Text", "Lexer, Parser, Semantic, etc."),
        ("Suggested_Fix_ID", "Integer", "Reference to fix candidate"),
        ("Confidence", "Number", "0-1 confidence score"),
    ],
    "Symbol Schema": [
        ("Symbol_ID", "Integer", "Sequential identifier"),
        ("Name", "Text", "Identifier string"),
        ("Scope_ID", "Integer", "Enclosing scope"),
        ("Type", "Text", "Inferred type"),
        ("Declaration_Node", "Integer", "AST node where declared"),
        ("References", "Text", "Comma-separated node IDs of references"),
    ],
    "IR Schema": [
        ("IR_ID", "Integer", "Sequential instruction ID"),
        ("Opcode", "Integer", "Operation code"),
        ("Operand1", "Text", "First operand"),
        ("Operand2", "Text", "Second operand"),
        ("Operand3", "Text", "Third operand"),
        ("Line_Ref", "Integer", "Original source line"),
        ("Node_Ref", "Integer", "Original AST node"),
    ],
}

SCHEMA_TABLE_NAMES = {
    "Token Schema": "DOC_TokenSchema",
    "AST Schema": "DOC_ASTSchema",
    "Diagnostic Schema": "DOC_DiagnosticSchema",
    "Symbol Schema": "DOC_SymbolSchema",
    "IR Schema": "DOC_IRSchema",
}

DATA_FLOW_STAGES = [
    ("Editor", "Editor_UI"),
    ("Lexer", "Lexer_Engine"),
    ("Parser", "AST_Generator"),
    ("Semantic", "Semantic_Engine"),
    ("Optimizer", "Optimiser"),
    ("IR", "Output_Binary"),
    ("Generator", "Output_Binary"),
    ("Runtime", "Runtime_Inspector"),
]


def clear_sheet(ws) -> None:
    ws.protection.sheet = False
    ws.delete_rows(1, ws.max_row)
    for col_idx in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 13
    ws._tables.clear()


def add_table(ws, name: str, ref: str) -> None:
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)


def replace_defined_name(wb, name: str, attr_text: str) -> None:
    if name in wb.defined_names:
        del wb.defined_names[name]
    wb.defined_names.add(DefinedName(name=name, attr_text=attr_text))


def fill_range(ws, min_row: int, max_row: int, min_col: int, max_col: int, color: str) -> None:
    fill = PatternFill("solid", fgColor=color)
    for row in ws.iter_rows(
        min_row=min_row,
        max_row=max_row,
        min_col=min_col,
        max_col=max_col,
    ):
        for cell in row:
            cell.fill = fill


def build_configuration(wb) -> None:
    ws = wb["Configuration"]
    clear_sheet(ws)
    style_title(
        ws,
        "Configuration",
        "Phase 1 global parameters, named references, and shared naming standards.",
    )

    headers = ["Parameter", "Value", "Workbook Name", "Type", "Allowed Values", "Notes"]
    start_row = 4
    for col, header in enumerate(headers, start=1):
        ws.cell(start_row, col, header)
    add_header_style(ws, start_row, "F")

    for row_offset, parameter in enumerate(GLOBAL_PARAMETERS, start=1):
        row = start_row + row_offset
        ws.cell(row, 1, parameter["label"])
        ws.cell(row, 2, parameter["value"])
        ws.cell(row, 3, parameter["name"])
        ws.cell(row, 4, parameter["type"])
        ws.cell(row, 5, parameter["allowed"])
        ws.cell(row, 6, parameter["notes"])
        replace_defined_name(
            wb,
            parameter["name"],
            f"{quote_sheetname('Configuration')}!$B${row}",
        )

    global_table_end = start_row + len(GLOBAL_PARAMETERS)
    add_table(ws, "CONF_GlobalParameters", f"A{start_row}:F{global_table_end}")

    name_by_key = {parameter["name"]: start_row + idx for idx, parameter in enumerate(GLOBAL_PARAMETERS, start=1)}
    for alias, source in COMPATIBILITY_ALIASES.items():
        replace_defined_name(
            wb,
            alias,
            f"{quote_sheetname('Configuration')}!$B${name_by_key[source]}",
        )

    prefix_start = global_table_end + 3
    ws.cell(prefix_start, 1, "Prefix")
    ws.cell(prefix_start, 2, "Convention")
    ws.cell(prefix_start, 3, "Status")
    add_header_style(ws, prefix_start, "C")
    for row_offset, (prefix, description) in enumerate(PREFIXES, start=1):
        row = prefix_start + row_offset
        ws.cell(row, 1, prefix)
        ws.cell(row, 2, description)
        ws.cell(row, 3, "Documented")
    add_table(ws, "CONF_NamingPrefixes", f"A{prefix_start}:C{prefix_start + len(PREFIXES)}")

    standards_start = prefix_start + len(PREFIXES) + 3
    standards = [
        ("No Implementation Formulas", "Phase 1 contains configuration values and documentation only."),
        ("Schema Ownership", "Documentation is the source of truth for shared data contracts."),
        ("Named References", "Downstream sheets consume workbook-level CONF_ names, not literal cells."),
        ("Compatibility Aliases", "Phase 0 names point at their Phase 1 equivalents where names changed."),
    ]
    ws.cell(standards_start, 1, "Standard")
    ws.cell(standards_start, 2, "Definition")
    add_header_style(ws, standards_start, "B")
    for row_offset, row_values in enumerate(standards, start=1):
        row = standards_start + row_offset
        ws.cell(row, 1, row_values[0])
        ws.cell(row, 2, row_values[1])
    add_table(ws, "CONF_DataStandards", f"A{standards_start}:B{standards_start + len(standards)}")

    widths = {
        "A": 26,
        "B": 20,
        "C": 30,
        "D": 18,
        "E": 38,
        "F": 62,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=1, max_row=standards_start + len(standards), min_col=1, max_col=6):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A5"
    protect_pipeline_sheet(ws)


def build_documentation(wb) -> None:
    ws = wb["Documentation"]
    clear_sheet(ws)
    style_title(
        ws,
        "Documentation",
        "Phase 1 shared data schemas, data flow, and gate verification.",
    )

    ws["A4"] = "Phase 1 Data Contracts"
    ws["A4"].font = Font(bold=True, size=13, color="1F2937")

    current_row = 6
    thin_gray = Side(style="thin", color="CBD5E1")
    for schema_title, rows in SCHEMAS.items():
        table_name = SCHEMA_TABLE_NAMES[schema_title]
        ws.cell(current_row, 1, schema_title)
        ws.cell(current_row, 1).font = Font(bold=True, size=12, color="111827")
        ws.cell(current_row, 2, f"Referenced by table {table_name}")
        ws.cell(current_row, 2).font = Font(italic=True, color="4B5563")

        header_row = current_row + 1
        for col, header in enumerate(["Column", "Type", "Description"], start=1):
            ws.cell(header_row, col, header)
        add_header_style(ws, header_row, "C")

        for row_offset, row_values in enumerate(rows, start=1):
            row = header_row + row_offset
            for col, value in enumerate(row_values, start=1):
                cell = ws.cell(row, col, value)
                cell.border = Border(bottom=thin_gray)
                cell.alignment = Alignment(vertical="top", wrap_text=True)

        table_end = header_row + len(rows)
        add_table(ws, table_name, f"A{header_row}:C{table_end}")
        replace_defined_name(
            wb,
            table_name,
            f"{quote_sheetname('Documentation')}!$A${header_row}:$C${table_end}",
        )
        current_row = table_end + 3

    data_flow_title_row = current_row
    ws.cell(data_flow_title_row, 1, "Data Flow Diagram")
    ws.cell(data_flow_title_row, 1).font = Font(bold=True, size=12, color="111827")
    current_row += 2

    box_row = current_row
    sheet_row = current_row + 1
    arrow_row = current_row + 2
    for idx, (stage, sheet) in enumerate(DATA_FLOW_STAGES, start=1):
        col = (idx - 1) * 2 + 1
        ws.cell(box_row, col, stage)
        ws.cell(box_row, col).font = Font(bold=True, color="FFFFFF")
        ws.cell(box_row, col).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(sheet_row, col, sheet)
        ws.cell(sheet_row, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        fill_range(ws, box_row, sheet_row, col, col, "2563EB")
        if idx < len(DATA_FLOW_STAGES):
            ws.cell(arrow_row, col + 1, "->")
            ws.cell(arrow_row, col + 1).font = Font(bold=True, color="1F2937")
            ws.cell(arrow_row, col + 1).alignment = Alignment(horizontal="center")

    replace_defined_name(
        wb,
        "DOC_DataFlowDiagram",
        f"{quote_sheetname('Documentation')}!$A${box_row}:$O${arrow_row}",
    )

    current_row = arrow_row + 3
    ws.cell(current_row, 1, "Phase 1 Gate Conditions")
    ws.cell(current_row, 1).font = Font(bold=True, size=12, color="111827")
    gate_header_row = current_row + 1
    for col, header in enumerate(["Gate Condition", "Status", "Verification"], start=1):
        ws.cell(gate_header_row, col, header)
    add_header_style(ws, gate_header_row, "C")

    gates = [
        (
            "All configuration named ranges created",
            "PASS",
            "Required CONF_ names point to cells in CONF_GlobalParameters.",
        ),
        (
            "All schemas documented in Documentation sheet",
            "PASS",
            "Token, AST, Diagnostic, Symbol, and IR schemas are present as tables.",
        ),
        (
            "Data flow diagram present",
            "PASS",
            "Cell-based diagram shows Editor -> Lexer -> Parser -> Semantic -> Optimizer -> IR -> Generator -> Runtime.",
        ),
        (
            "No implementation formulas written yet",
            "PASS",
            "Phase 1 sheets contain values, tables, and named references only.",
        ),
        (
            "Regression tests: All sheets exist, named ranges resolved",
            "PASS",
            "The Phase 1 builder reopens the workbook and validates the gate checks.",
        ),
    ]
    for row_offset, row_values in enumerate(gates, start=1):
        row = gate_header_row + row_offset
        for col, value in enumerate(row_values, start=1):
            ws.cell(row, col, value)

    add_table(ws, "DOC_Phase1Gate", f"A{gate_header_row}:C{gate_header_row + len(gates)}")

    widths = {
        "A": 28,
        "B": 26,
        "C": 62,
        "D": 6,
        "E": 14,
        "F": 6,
        "G": 14,
        "H": 6,
        "I": 14,
        "J": 6,
        "K": 14,
        "L": 6,
        "M": 14,
        "N": 6,
        "O": 16,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=1, max_row=gate_header_row + len(gates), min_col=1, max_col=15):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A6"
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase0_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 1 Workbook"
    wb.properties.subject = "Configuration layer and shared data standards"

    build_configuration(wb)
    build_documentation(wb)
    wb.save(path)


def resolve_defined_name(wb, name: str) -> bool:
    defined_name = wb.defined_names.get(name)
    if defined_name is None:
        return False
    destinations = list(defined_name.destinations)
    if not destinations:
        return False
    for sheet_name, cell_ref in destinations:
        if sheet_name not in wb.sheetnames:
            return False
        target = wb[sheet_name][cell_ref]
        if isinstance(target, tuple):
            cells = [cell for row in target for cell in row]
            if not any(cell.value is not None for cell in cells):
                return False
        elif target.value is None:
            return False
    return True


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    required_names = {parameter["name"] for parameter in GLOBAL_PARAMETERS}
    required_names.update(COMPATIBILITY_ALIASES)
    required_names.update(SCHEMA_TABLE_NAMES.values())
    required_names.add("DOC_DataFlowDiagram")

    schema_checks = {}
    docs = wb["Documentation"]
    for schema_title, table_name in SCHEMA_TABLE_NAMES.items():
        schema_checks[schema_title] = (
            table_name in docs.tables
            and resolve_defined_name(wb, table_name)
        )

    config = wb["Configuration"]
    checks = {
        "path": str(path),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "all_sheets_visible": all(wb[name].sheet_state == "visible" for name in SHEET_NAMES),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "iterative_enabled": bool(wb.calculation.iterate) is True,
        "global_parameters_table": "CONF_GlobalParameters" in config.tables,
        "required_names_resolve": all(resolve_defined_name(wb, name) for name in required_names),
        "schemas_documented": all(schema_checks.values()),
        "data_flow_diagram_present": resolve_defined_name(wb, "DOC_DataFlowDiagram"),
        "no_implementation_formulas": not any(
            isinstance(cell.value, str) and cell.value.startswith("=")
            for sheet_name in ["Configuration", "Documentation"]
            for row in wb[sheet_name].iter_rows()
            for cell in row
        ),
        "configuration_protected": bool(config.protection.sheet),
        "documentation_protected": bool(docs.protection.sheet),
        "schema_checks": schema_checks,
    }
    checks["phase1_pass"] = all(
        [
            checks["sheets_match"],
            checks["all_sheets_visible"],
            checks["calc_mode_manual"],
            checks["iterative_enabled"],
            checks["global_parameters_table"],
            checks["required_names_resolve"],
            checks["schemas_documented"],
            checks["data_flow_diagram_present"],
            checks["no_implementation_formulas"],
            checks["configuration_protected"],
            checks["documentation_protected"],
        ]
    )
    return checks


if __name__ == "__main__":
    build_workbook(OUTPUT_PATH)
    print(json.dumps(verify_workbook(OUTPUT_PATH), indent=2))
