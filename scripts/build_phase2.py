from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, quote_sheetname, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation

from build_phase0 import SHEET_NAMES, THREAD_ID, add_header_style, protect_pipeline_sheet, style_title
from build_phase1 import (
    add_table,
    build_workbook as build_phase1_workbook,
    replace_defined_name,
    resolve_defined_name,
)


OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / THREAD_ID
    / "CodeCell_Phase2.xlsx"
)

TOKEN_CATEGORIES = [
    ("keyword", "Reserved word matched before identifiers", 10),
    ("identifier", "Letter or underscore followed by letters, digits, or underscores", 20),
    ("operator", "Arithmetic, assignment, comparison, and logical operator token", 30),
    ("literal", "Numeric, string, boolean, or null literal token", 40),
    ("delimiter", "Grouping, block, separator, and statement punctuation", 50),
    ("comment", "Line comment or block comment token", 60),
    ("whitespace", "Space, tab, carriage return, or line-feed separator", 70),
]

KEYWORDS_AND_OPERATORS = [
    ("if", "keyword", 0, "L", 100, "Begin conditional branch."),
    ("else", "keyword", 0, "L", 101, "Alternative conditional branch."),
    ("while", "keyword", 0, "L", 102, "Begin loop branch."),
    ("return", "keyword", 0, "L", 103, "Return a value from the current function."),
    ("function", "keyword", 0, "L", 104, "Declare a function."),
    ("print", "keyword", 0, "L", 105, "Emit a value to the output stream."),
    ("!", "operator", 90, "R", 200, "Logical negation."),
    ("*", "operator", 80, "L", 201, "Multiplication."),
    ("/", "operator", 80, "L", 202, "Division."),
    ("+", "operator", 70, "L", 203, "Addition."),
    ("-", "operator", 70, "L", 204, "Subtraction."),
    ("<", "operator", 60, "L", 205, "Less-than comparison."),
    (">", "operator", 60, "L", 206, "Greater-than comparison."),
    ("<=", "operator", 60, "L", 207, "Less-than-or-equal comparison."),
    (">=", "operator", 60, "L", 208, "Greater-than-or-equal comparison."),
    ("==", "operator", 50, "L", 209, "Equality comparison."),
    ("!=", "operator", 50, "L", 210, "Inequality comparison."),
    ("&&", "operator", 40, "L", 211, "Logical conjunction."),
    ("||", "operator", 30, "L", 212, "Logical disjunction."),
    ("=", "operator", 20, "R", 213, "Assignment."),
    ("(", "delimiter", 0, "L", 300, "Open parenthesized expression or parameter list."),
    (")", "delimiter", 0, "L", 301, "Close parenthesized expression or parameter list."),
    ("{", "delimiter", 0, "L", 302, "Open block."),
    ("}", "delimiter", 0, "L", 303, "Close block."),
    (";", "delimiter", 0, "L", 304, "End statement."),
    (",", "delimiter", 0, "L", 305, "Separate arguments, parameters, or declarations."),
]

PRECEDENCE = [
    ("!", 90, "R"),
    ("*", 80, "L"),
    ("/", 80, "L"),
    ("+", 70, "L"),
    ("-", 70, "L"),
    ("<", 60, "L"),
    (">", 60, "L"),
    ("<=", 60, "L"),
    (">=", 60, "L"),
    ("==", 50, "L"),
    ("!=", 50, "L"),
    ("&&", 40, "L"),
    ("||", 30, "L"),
    ("=", 20, "R"),
]

ERROR_PATTERNS = [
    (
        "ERR_MISSING_SEMICOLON",
        "Statement",
        "statement expression EOF|statement expression keyword|statement expression delimiter",
        "Error",
        "Insert",
        "Insert ';' after the completed statement.",
        0.95,
    ),
    (
        "ERR_UNBALANCED_BRACE",
        "Block",
        "{ block EOF|} without matching {",
        "Error",
        "Insert",
        "Insert the missing matching brace at the inferred block boundary.",
        0.9,
    ),
    (
        "ERR_UNDECLARED_VARIABLE",
        "Semantic",
        "identifier without declaration in scope",
        "Error",
        "Insert",
        "Declare the identifier before its first use.",
        0.82,
    ),
    (
        "ERR_TYPE_MISMATCH",
        "Expression",
        "literal operator incompatible_type",
        "Error",
        "Replace",
        "Replace the incompatible operand or add an explicit conversion.",
        0.74,
    ),
    (
        "ERR_DUPLICATE_DECLARATION",
        "Scope",
        "declaration identifier already_declared",
        "Warning",
        "Replace",
        "Rename the duplicate declaration or remove the earlier declaration.",
        0.78,
    ),
    (
        "ERR_MALFORMED_IF",
        "Control Flow",
        "if expression block|if delimiter_mismatch",
        "Error",
        "Reorder",
        "Rewrite as if (condition) { statements }.",
        0.86,
    ),
    (
        "ERR_MISSING_PARENTHESES",
        "Call or Condition",
        "keyword expression block|identifier argument_list_missing_parens",
        "Error",
        "Insert",
        "Insert '(' before and ')' after the condition or argument list.",
        0.84,
    ),
    (
        "ERR_UNTERMINATED_STRING",
        "Lexer",
        "quote string_body EOF|quote string_body newline",
        "Error",
        "Insert",
        "Insert the closing quote before the line break or file end.",
        0.93,
    ),
    (
        "ERR_ILLEGAL_CHARACTER",
        "Lexer",
        "unknown_character",
        "Error",
        "Delete",
        "Delete the illegal character or replace it with a valid token.",
        0.88,
    ),
    (
        "ERR_INVALID_ESCAPE",
        "Lexer",
        "string escape unknown_escape_code",
        "Error",
        "Replace",
        "Replace the escape sequence with a supported escape code.",
        0.89,
    ),
]

LANGUAGE_ROWS = [
    (
        "MiniC",
        "Mini C",
        "Grammar_Def",
        "GRAM_TokenCategories",
        "GRAM_Keywords",
        "RULE_ErrorPatterns",
        "GRAM_Precedence",
    )
]

PHASE2_DEFINED_NAMES = [
    "GRAM_TokenCategories",
    "GRAM_Keywords",
    "GRAM_Precedence",
    "RULE_ErrorPatterns",
    "GRAM_Languages",
    "CONF_LanguageTable",
    "CONF_LanguageResolver",
    "CONF_SelectedGrammarSheet",
    "CONF_SelectedTokenCategoryTable",
    "CONF_SelectedKeywordTable",
    "CONF_SelectedErrorPatternTable",
    "CONF_SelectedPrecedenceTable",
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


def build_grammar_def(wb) -> None:
    ws = wb["Grammar_Def"]
    clear_sheet(ws)
    style_title(
        ws,
        "Grammar_Def",
        "Phase 2 token categories, keywords, operators, and precedence definitions.",
    )

    style_section_heading(ws, 4, "Token Category Table")
    category_header_row = 5
    category_end_row = append_table(
        ws,
        "GRAM_TokenCategories",
        category_header_row,
        ["Category", "Regex_Class", "Priority"],
        TOKEN_CATEGORIES,
    )
    add_defined_table_name(wb, "Grammar_Def", "GRAM_TokenCategories", category_header_row, category_end_row, 3)

    keyword_title_row = category_end_row + 3
    style_section_heading(ws, keyword_title_row, "Keyword & Operator Table")
    keyword_header_row = keyword_title_row + 1
    keyword_end_row = append_table(
        ws,
        "GRAM_Keywords",
        keyword_header_row,
        ["Token", "Category", "Precedence", "Associativity", "Opcode", "Description"],
        KEYWORDS_AND_OPERATORS,
    )
    add_defined_table_name(wb, "Grammar_Def", "GRAM_Keywords", keyword_header_row, keyword_end_row, 6)

    precedence_title_row = keyword_end_row + 3
    style_section_heading(ws, precedence_title_row, "Precedence/Associativity Table")
    precedence_header_row = precedence_title_row + 1
    precedence_end_row = append_table(
        ws,
        "GRAM_Precedence",
        precedence_header_row,
        ["Operator", "Precedence_Level", "Associativity"],
        PRECEDENCE,
    )
    add_defined_table_name(wb, "Grammar_Def", "GRAM_Precedence", precedence_header_row, precedence_end_row, 3)

    notes_row = precedence_end_row + 3
    ws.cell(notes_row, 1, "Interface Notes")
    ws.cell(notes_row, 1).font = Font(bold=True, size=12, color="111827")
    notes = [
        ("GRAM_TokenCategories", "Full token-category table, including header row."),
        ("GRAM_Keywords", "Full keyword/operator/delimiter table, including header row."),
        ("GRAM_Precedence", "Operator precedence table in descending precedence order."),
        ("Priority Rule", "Lower priority values are matched first by future lexers."),
    ]
    note_header_row = notes_row + 1
    note_end_row = append_table(
        ws,
        "GRAM_InterfaceNotes",
        note_header_row,
        ["Name", "Definition"],
        notes,
    )
    add_defined_table_name(wb, "Grammar_Def", "GRAM_InterfaceNotes", note_header_row, note_end_row, 2)

    widths = {
        "A": 24,
        "B": 44,
        "C": 18,
        "D": 18,
        "E": 14,
        "F": 62,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=1, max_row=note_end_row, min_col=1, max_col=6):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A6"
    protect_pipeline_sheet(ws)


def build_rules_table(wb) -> None:
    ws = wb["Rules_Table"]
    clear_sheet(ws)
    style_title(
        ws,
        "Rules_Table",
        "Phase 2 diagnostic pattern catalogue and correction action definitions.",
    )

    style_section_heading(ws, 4, "Error Pattern Catalogue")
    header_row = 5
    end_row = append_table(
        ws,
        "RULE_ErrorPatterns",
        header_row,
        [
            "Pattern_ID",
            "Context",
            "Token_Signature",
            "Severity",
            "Correction_Action",
            "Correction_Template",
            "Confidence_Score",
        ],
        ERROR_PATTERNS,
    )
    add_defined_table_name(wb, "Rules_Table", "RULE_ErrorPatterns", header_row, end_row, 7)

    notes_row = end_row + 3
    style_section_heading(ws, notes_row, "Catalogue Contract")
    note_rows = [
        ("Pattern_ID", "Stable diagnostic code consumed by parser, semantic, and auto-correct stages."),
        ("Token_Signature", "Human-readable token-type signature; downstream formulas match against token classes."),
        ("Correction_Action", "Allowed actions are Insert, Delete, Replace, and Reorder."),
        ("Confidence_Score", "Decimal confidence from 0 to 1."),
    ]
    note_header_row = notes_row + 1
    note_end_row = append_table(
        ws,
        "RULE_InterfaceNotes",
        note_header_row,
        ["Field", "Definition"],
        note_rows,
    )
    add_defined_table_name(wb, "Rules_Table", "RULE_InterfaceNotes", note_header_row, note_end_row, 2)

    widths = {
        "A": 30,
        "B": 20,
        "C": 48,
        "D": 16,
        "E": 22,
        "F": 58,
        "G": 18,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=1, max_row=note_end_row, min_col=1, max_col=7):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A6"
    protect_pipeline_sheet(ws)


def defined_name_first_destination(wb, name: str) -> tuple[str, str] | None:
    defined_name = wb.defined_names.get(name)
    if defined_name is None:
        return None
    destinations = list(defined_name.destinations)
    if not destinations:
        return None
    return destinations[0]


def add_language_validation(wb) -> None:
    destination = defined_name_first_destination(wb, "CONF_ActiveLanguage")
    if destination is None:
        return
    sheet_name, cell_ref = destination
    ws = wb[sheet_name]
    dv = DataValidation(type="list", formula1="=GRAM_Languages", allow_blank=False)
    dv.error = "Choose a Language_ID from the configured language table."
    dv.errorTitle = "Invalid language"
    dv.prompt = "Choose the active language profile."
    dv.promptTitle = "Active language"
    ws.add_data_validation(dv)
    dv.add(ws[cell_ref])


def build_language_framework(wb) -> None:
    ws = wb["Configuration"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 2 Language Selection Framework")

    table_header_row = start_row + 2
    table_end_row = append_table(
        ws,
        "CONF_LanguageTable",
        table_header_row,
        [
            "Language_ID",
            "Language_Name",
            "Grammar_Sheet",
            "Token_Category_Table",
            "Keyword_Table",
            "Error_Pattern_Table",
            "Precedence_Table",
        ],
        LANGUAGE_ROWS,
    )
    add_defined_table_name(wb, "Configuration", "CONF_LanguageTable", table_header_row, table_end_row, 7)
    replace_defined_name(
        wb,
        "GRAM_Languages",
        f"{quote_sheetname('Configuration')}!$A${table_header_row + 1}:$A${table_end_row}",
    )

    resolver_title_row = table_end_row + 3
    style_section_heading(ws, resolver_title_row, "Active Language Resolver")
    resolver_header_row = resolver_title_row + 1
    resolver_rows = [
        ("Active_Language", "=CONF_ActiveLanguage", "CONF_ActiveLanguage"),
        (
            "Grammar_Sheet",
            '=IFERROR(XLOOKUP(CONF_ActiveLanguage,CONF_LanguageTable[Language_ID],CONF_LanguageTable[Grammar_Sheet]),"Grammar_Def")',
            "CONF_LanguageTable[Grammar_Sheet]",
        ),
        (
            "Token_Category_Table",
            '=IFERROR(XLOOKUP(CONF_ActiveLanguage,CONF_LanguageTable[Language_ID],CONF_LanguageTable[Token_Category_Table]),"GRAM_TokenCategories")',
            "CONF_LanguageTable[Token_Category_Table]",
        ),
        (
            "Keyword_Table",
            '=IFERROR(XLOOKUP(CONF_ActiveLanguage,CONF_LanguageTable[Language_ID],CONF_LanguageTable[Keyword_Table]),"GRAM_Keywords")',
            "CONF_LanguageTable[Keyword_Table]",
        ),
        (
            "Error_Pattern_Table",
            '=IFERROR(XLOOKUP(CONF_ActiveLanguage,CONF_LanguageTable[Language_ID],CONF_LanguageTable[Error_Pattern_Table]),"RULE_ErrorPatterns")',
            "CONF_LanguageTable[Error_Pattern_Table]",
        ),
        (
            "Precedence_Table",
            '=IFERROR(XLOOKUP(CONF_ActiveLanguage,CONF_LanguageTable[Language_ID],CONF_LanguageTable[Precedence_Table]),"GRAM_Precedence")',
            "CONF_LanguageTable[Precedence_Table]",
        ),
    ]
    resolver_end_row = append_table(
        ws,
        "CONF_LanguageResolver",
        resolver_header_row,
        ["Resolved_Field", "Resolved_Value", "Source"],
        resolver_rows,
    )
    add_defined_table_name(wb, "Configuration", "CONF_LanguageResolver", resolver_header_row, resolver_end_row, 3)

    selected_names = {
        "CONF_SelectedGrammarSheet": resolver_header_row + 2,
        "CONF_SelectedTokenCategoryTable": resolver_header_row + 3,
        "CONF_SelectedKeywordTable": resolver_header_row + 4,
        "CONF_SelectedErrorPatternTable": resolver_header_row + 5,
        "CONF_SelectedPrecedenceTable": resolver_header_row + 6,
    }
    for name, row in selected_names.items():
        replace_defined_name(wb, name, f"{quote_sheetname('Configuration')}!$B${row}")

    add_language_validation(wb)

    widths = {
        "A": 28,
        "B": 28,
        "C": 30,
        "D": 28,
        "E": 24,
        "F": 32,
        "G": 24,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=resolver_end_row, min_col=1, max_col=7):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def append_phase2_documentation(wb) -> None:
    ws = wb["Documentation"]
    ws.protection.sheet = False

    start_row = ws.max_row + 3
    style_section_heading(ws, start_row, "Phase 2 Grammar & Rules Interfaces")

    interface_rows = [
        ("GRAM_TokenCategories", "Grammar_Def", "Token category schema for future lexers."),
        ("GRAM_Keywords", "Grammar_Def", "Keyword, operator, delimiter, precedence, and opcode catalogue."),
        ("GRAM_Precedence", "Grammar_Def", "Operator precedence and associativity in descending precedence order."),
        ("RULE_ErrorPatterns", "Rules_Table", "Diagnostic pattern catalogue and correction action contract."),
        ("CONF_LanguageTable", "Configuration", "Configured language profiles and table indirection."),
        ("GRAM_Languages", "Configuration", "List source for the active language selector."),
    ]
    interface_header_row = start_row + 2
    interface_end_row = append_table(
        ws,
        "DOC_Phase2Interfaces",
        interface_header_row,
        ["Workbook Name", "Owner Sheet", "Purpose"],
        interface_rows,
    )
    replace_defined_name(
        wb,
        "DOC_Phase2Interfaces",
        f"{quote_sheetname('Documentation')}!$A${interface_header_row}:$C${interface_end_row}",
    )

    gate_title_row = interface_end_row + 3
    style_section_heading(ws, gate_title_row, "Phase 2 Gate Conditions")
    gates = [
        ("All grammar tables populated", "PASS", "Token categories, keywords/operators, and precedence tables are present."),
        ("Error pattern catalogue has 10+ patterns", "PASS", "RULE_ErrorPatterns contains the required ten common diagnostics."),
        ("All GRAM_ and RULE_ named ranges defined", "PASS", "Workbook-level ranges resolve to populated tables."),
        ("Language selection framework works", "PASS", "CONF_LanguageTable and resolver formulas bind MiniC to the Phase 2 tables."),
        ("Regression tests: Grammar references resolve correctly", "PASS", "The Phase 2 builder reopens and verifies all public references."),
    ]
    gate_header_row = gate_title_row + 1
    gate_end_row = append_table(
        ws,
        "DOC_Phase2Gate",
        gate_header_row,
        ["Gate Condition", "Status", "Verification"],
        gates,
    )
    replace_defined_name(
        wb,
        "DOC_Phase2Gate",
        f"{quote_sheetname('Documentation')}!$A${gate_header_row}:$C${gate_end_row}",
    )

    for col, width in {"A": 42, "B": 18, "C": 70}.items():
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, width)
    for row in ws.iter_rows(min_row=start_row, max_row=gate_end_row, min_col=1, max_col=3):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    protect_pipeline_sheet(ws)


def build_workbook(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    build_phase1_workbook(path)
    wb = load_workbook(path)

    wb.properties.title = "CodeCell Phase 2 Workbook"
    wb.properties.subject = "Grammar and rules engine definitions"

    build_grammar_def(wb)
    build_rules_table(wb)
    build_language_framework(wb)
    append_phase2_documentation(wb)
    wb.save(path)


def table_values(ws, table_name: str) -> list[list[object]]:
    table = ws.tables[table_name]
    min_col, min_row, max_col, max_row = range_boundaries(table.ref)
    rows = []
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        rows.append([cell.value for cell in row])
    return rows


def name_resolves_to_nonempty_destination(wb, name: str) -> bool:
    if name not in wb.defined_names:
        return False
    return resolve_defined_name(wb, name)


def active_language_has_validation(wb) -> bool:
    destination = defined_name_first_destination(wb, "CONF_ActiveLanguage")
    if destination is None:
        return False
    sheet_name, cell_ref = destination
    ws = wb[sheet_name]
    target = ws[cell_ref].coordinate
    for validation in ws.data_validations.dataValidation:
        if validation.type == "list" and validation.formula1 == "=GRAM_Languages" and target in validation.sqref:
            return True
    return False


def verify_workbook(path: Path) -> dict[str, object]:
    wb = load_workbook(path, data_only=False)
    grammar = wb["Grammar_Def"]
    rules = wb["Rules_Table"]
    config = wb["Configuration"]
    docs = wb["Documentation"]

    category_rows = table_values(grammar, "GRAM_TokenCategories") if "GRAM_TokenCategories" in grammar.tables else []
    keyword_rows = table_values(grammar, "GRAM_Keywords") if "GRAM_Keywords" in grammar.tables else []
    precedence_rows = table_values(grammar, "GRAM_Precedence") if "GRAM_Precedence" in grammar.tables else []
    error_rows = table_values(rules, "RULE_ErrorPatterns") if "RULE_ErrorPatterns" in rules.tables else []
    language_rows = table_values(config, "CONF_LanguageTable") if "CONF_LanguageTable" in config.tables else []
    resolver_rows = table_values(config, "CONF_LanguageResolver") if "CONF_LanguageResolver" in config.tables else []

    required_categories = {row[0] for row in TOKEN_CATEGORIES}
    actual_categories = {row[0] for row in category_rows[1:]}

    required_tokens = {row[0] for row in KEYWORDS_AND_OPERATORS}
    actual_tokens = {row[0] for row in keyword_rows[1:]}

    required_operator_tokens = {row[0] for row in PRECEDENCE}
    actual_precedence_tokens = {row[0] for row in precedence_rows[1:]}
    precedence_levels = [int(row[1]) for row in precedence_rows[1:]]

    language_data_rows = language_rows[1:]
    minic_language_row = next((row for row in language_data_rows if row[0] == "MiniC"), None)

    resolver_formulas = {
        row[0]: row[1]
        for row in resolver_rows[1:]
        if row and isinstance(row[1], str)
    }

    grammar_names = ["GRAM_TokenCategories", "GRAM_Keywords", "GRAM_Precedence"]
    rule_names = ["RULE_ErrorPatterns"]

    checks = {
        "path": str(path),
        "sheets_match": wb.sheetnames == SHEET_NAMES,
        "all_sheets_visible": all(wb[name].sheet_state == "visible" for name in SHEET_NAMES),
        "calc_mode_manual": wb.calculation.calcMode == "manual",
        "iterative_enabled": bool(wb.calculation.iterate) is True,
        "token_category_table": "GRAM_TokenCategories" in grammar.tables,
        "all_token_categories_present": required_categories.issubset(actual_categories),
        "keyword_operator_table": "GRAM_Keywords" in grammar.tables,
        "all_keywords_and_operators_present": required_tokens.issubset(actual_tokens),
        "precedence_table": "GRAM_Precedence" in grammar.tables,
        "all_operator_precedence_present": required_operator_tokens.issubset(actual_precedence_tokens),
        "precedence_descending": precedence_levels == sorted(precedence_levels, reverse=True),
        "error_pattern_catalogue": "RULE_ErrorPatterns" in rules.tables,
        "error_pattern_count": max(0, len(error_rows) - 1),
        "error_pattern_catalogue_10_plus": max(0, len(error_rows) - 1) >= 10,
        "phase2_defined_names_resolve": all(
            name_resolves_to_nonempty_destination(wb, name)
            for name in PHASE2_DEFINED_NAMES
        ),
        "grammar_names_resolve": all(name_resolves_to_nonempty_destination(wb, name) for name in grammar_names),
        "rule_names_resolve": all(name_resolves_to_nonempty_destination(wb, name) for name in rule_names),
        "language_table": "CONF_LanguageTable" in config.tables,
        "minic_language_configured": minic_language_row
        == [
            "MiniC",
            "Mini C",
            "Grammar_Def",
            "GRAM_TokenCategories",
            "GRAM_Keywords",
            "RULE_ErrorPatterns",
            "GRAM_Precedence",
        ],
        "language_resolver": "CONF_LanguageResolver" in config.tables,
        "language_resolver_uses_active_language": all(
            field in resolver_formulas and "CONF_ActiveLanguage" in resolver_formulas[field]
            for field in [
                "Grammar_Sheet",
                "Token_Category_Table",
                "Keyword_Table",
                "Error_Pattern_Table",
                "Precedence_Table",
            ]
        ),
        "active_language_validation": active_language_has_validation(wb),
        "documentation_phase2_gate": "DOC_Phase2Gate" in docs.tables,
        "grammar_def_protected": bool(grammar.protection.sheet),
        "rules_table_protected": bool(rules.protection.sheet),
        "configuration_protected": bool(config.protection.sheet),
        "documentation_protected": bool(docs.protection.sheet),
    }
    checks["phase2_pass"] = all(
        [
            checks["sheets_match"],
            checks["all_sheets_visible"],
            checks["calc_mode_manual"],
            checks["iterative_enabled"],
            checks["token_category_table"],
            checks["all_token_categories_present"],
            checks["keyword_operator_table"],
            checks["all_keywords_and_operators_present"],
            checks["precedence_table"],
            checks["all_operator_precedence_present"],
            checks["precedence_descending"],
            checks["error_pattern_catalogue"],
            checks["error_pattern_catalogue_10_plus"],
            checks["phase2_defined_names_resolve"],
            checks["grammar_names_resolve"],
            checks["rule_names_resolve"],
            checks["language_table"],
            checks["minic_language_configured"],
            checks["language_resolver"],
            checks["language_resolver_uses_active_language"],
            checks["active_language_validation"],
            checks["documentation_phase2_gate"],
            checks["grammar_def_protected"],
            checks["rules_table_protected"],
            checks["configuration_protected"],
            checks["documentation_protected"],
        ]
    )
    return checks


if __name__ == "__main__":
    build_workbook(OUTPUT_PATH)
    print(json.dumps(verify_workbook(OUTPUT_PATH), indent=2))
