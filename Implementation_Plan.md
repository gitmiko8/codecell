# The Ultimate Cell-Core IDE Implementation Blueprint
## Synthesized from Gemini, ChatGPT, and DeepSeek Plans
### Optimized for AI Agent Implementation with Minimal Friction

---

# Part 0: Executive Overview & Implementation Philosophy

## The Three-Source Synthesis

After exhaustive analysis of all three implementation plans, this document synthesizes the optimal elements from each:

| Source | Primary Strength | Contribution to Ultimate Plan |
|--------|------------------|-------------------------------|
| **Gemini** | Execution Discipline | Strict sequential execution rules, immutable data contracts, zero-recursion mandate, error isolation, "worksheet-as-microservice" philosophy |
| **ChatGPT** | Systems Architecture | Clear dependency hierarchy, formal interface freezes, intermediate representation (IR), layer separation, postponement of optimization |
| **DeepSeek** | Implementation Specificity | Granular Excel mechanics, named ranges, verification checkpoints, workbook settings, LAMBDA function definitions, test criteria |

## The Critical Missing Element (Formal Implementation Gates)

All three plans omitted a crucial component: **formal implementation gates with interface freezes**.

This ultimate plan adds:

```
Phase Implementation
        ↓
    Validation (All tests pass)
        ↓
    Interface Freeze (No changes to public interfaces)
        ↓
    Regression Testing (Existing functionality still works)
        ↓
    Documentation Update (Named ranges, LAMBDAs, dependencies)
        ↓
    Lock Completed Sheets (Protected, hidden)
        ↓
    ONLY THEN CONTINUE TO NEXT PHASE
```

## Why This Structure Minimizes Implementation Friction

| Problem This Solves | Mechanism |
|---------------------|-----------|
| **Forward dependencies** | All phases ordered by dependency graph; no phase references undefined outputs |
| **Architectural drift** | Data contracts defined before any implementation; frozen at each gate |
| **Recursive overflow** | All parsers use iterative trampolines (REDUCE/SCAN) |
| **Cascading failures** | IFERROR wrappers at every stage output boundary |
| **Reimplementation** | Shared utility library built before any compiler logic |
| **Stale interfaces** | Interface freeze prevents downstream from relying on changing APIs |
| **Regression** | Tests at every phase gate catch breaks immediately |
| **Config drift** | No hardcoded values; all references to Configuration layer |
| **Performance debt** | Optimization explicitly deferred to Phase 15 |

---

# Part I: Universal Agent Directives (Gemini + Additions)

## The Implementation Constitution

Before writing any formulas, the AI agent must internalize these immutable rules:

### 1. Sequential Execution Discipline
- **Never** proceed to step N+1 until step N is fully defined, validated, mocked, and interface-frozen
- **Never** forward-reference undefined named ranges or outputs
- **Never** implement downstream systems before upstream contracts are finalized

### 2. Data Contracts (Immutable)
- Every inter-sheet dependency must interact **only** with the defined schema arrays
- Treat each worksheet as an isolated microservice
- Every sheet publishes **one** documented output interface
- Every sheet consumes **only** the immediate upstream dependency's output

### 3. Zero-Recursion Mandate
- Excel's LAMBDA recursion limit (~512 levels) will break standard parsers
- All AST traversal, parsing, and lexing must be implemented as **Iterative Trampolines**
- Use `REDUCE`, `SCAN`, and stack-based state accumulators
- **Never** use LAMBDA self-reference for loops or recursion

### 4. Cascading Error Isolation
- Wrap all worksheet output arrays in `IFERROR(..., [Fallback Schema])`
- A missing semicolon yields an explicit ERROR token, not `#CALC!` or `#VALUE!`
- No error should propagate to the user as an Excel error; all must become structured diagnostics

### 5. No Embedded Logic
- Logic lives in **LAMBDAs**
- Definitions live in **Tables**
- Configurable values live in **Configuration**
- **Never** hardcode operators, keywords, or error strings inside formulas

### 6. Pure Functions Only
- All logic via Excel formulas, Named Expressions, and LAMBDAs
- **No VBA** for core logic; Office Scripts only for trigger/button actions
- All LAMBDAs are pure (no side effects)

### 7. No Duplication
- **No duplicated business logic**
- Every reusable function lives once in the Utility Library
- All logic references configuration tables rather than hardcoded values

### 8. Graceful Degradation
- Every feature must degrade gracefully with `IFERROR` wrappers
- Empty upstream inputs produce "Waiting for input..." message, not errors

### 9. No Premature Optimization
- **Never optimize before correctness is established**
- Performance layer is Phase 15—explicitly deferred

### 10. Test After Every Phase
- Create unit tests, integration tests, and regression tests for each component
- Tests must pass before interface freeze can occur

---

# Part II: Universal Data Contracts (Schemas)

## Defined Before Any Implementation

### Token Schema
| Column | Type | Description |
|--------|------|-------------|
| Token_ID | Integer | Sequential identifier |
| Lexeme | Text | Raw string value |
| Type | Text | From META_TokenCategories |
| Line | Integer | 1-based source line |
| Column | Integer | 1-based source column |
| Length | Integer | Character length |
| Flags | Text | Metadata (error, escape, etc.) |

### AST Node Schema
| Column | Type | Description |
|--------|------|-------------|
| Node_ID | Integer | Sequential identifier |
| Parent_ID | Integer | Reference to parent node |
| Node_Type | Text | Program, Function, If, While, etc. |
| Start_Token_Index | Integer | First token in this node |
| Token_Count | Integer | Number of tokens in this node |
| Children_Start | Integer | First child node ID |
| Children_Count | Integer | Number of child nodes |
| Scope_ID | Integer | Scope identifier for this node |
| Metadata | Text | Additional data (TailCall, etc.) |

### Diagnostic Schema
| Column | Type | Description |
|--------|------|-------------|
| Diagnostic_ID | Integer | Sequential identifier |
| Severity | Text | Error, Warning, Info |
| Code | Text | From META_ErrorPatterns |
| Line | Integer | Source line |
| Column | Integer | Source column |
| Message | Text | Human-readable description |
| Source_Stage | Text | Lexer, Parser, Semantic, etc. |
| Suggested_Fix_ID | Integer | Reference to fix candidate |
| Confidence | Number | 0-1 confidence score |

### Symbol Schema
| Column | Type | Description |
|--------|------|-------------|
| Symbol_ID | Integer | Sequential identifier |
| Name | Text | Identifier string |
| Scope_ID | Integer | Enclosing scope |
| Type | Text | Inferred type |
| Declaration_Node | Integer | AST node where declared |
| References | Text | Comma-separated node IDs of references |

### Intermediate Representation (IR) Schema
| Column | Type | Description |
|--------|------|-------------|
| IR_ID | Integer | Sequential instruction ID |
| Opcode | Integer | Operation code |
| Operand1 | Text | First operand |
| Operand2 | Text | Second operand |
| Operand3 | Text | Third operand |
| Line_Ref | Integer | Original source line |
| Node_Ref | Integer | Original AST node |

### Runtime State Schema
| Column | Type | Description |
|--------|------|-------------|
| Step | Integer | Execution step number |
| PC | Integer | Program counter (instruction index) |
| Stack | Text | Serialized stack content |
| Scope_ID | Integer | Current scope |
| Variable_Map | Text | Serialized variables |
| Line_Ref | Integer | Current source line |

---

# Part III: The Linear Implementation Pipeline

## Phase 0: Physical Environment & Calculation Regime

**Objective**: Establish the physical limits and calculation rules of the host environment to allow self-referential states without crashing.

| Step | Action | Verification |
|------|--------|--------------|
| **0.1** | Create blank workbook. Delete default sheets. Create exactly 15 sheets in this left-to-right order: `Editor_UI`, `Lexer_Engine`, `AST_Generator`, `Semantic_Engine`, `Auto_Correct`, `Optimiser`, `Output_Binary`, `Runtime_Inspector`, `Rules_Table`, `Grammar_Def`, `Symbol_Table`, `Diagnostics`, `History_Archive`, `Configuration`, `Documentation`. | All 15 sheets present and visible. |
| **0.2** | Set Workbook Calculation to **Manual** (`Formulas → Calculation Options → Manual`). Enable **Iterative Calculation** (`File → Options → Formulas → Enable iterative calculation`, max iterations 1000, max change 0.001). | No automatic recalculation; "Calculate Now" button visible. |
| **0.3** | Protect all sheets except `Editor_UI` with no password, locking all cells. | Protected sheets reject edits. |
| **0.4** | Create workbook-level Named Ranges: `CONF_CalcMode`, `CONF_ActiveLanguage`, `CONF_OptLevel`, `CONF_ParserLimit`, `CONF_OutputFormat`, `CONF_DebugMode`, `CONF_PipelineDirty`. | All names appear in Name Manager. |
| **0.5** | Set naming prefixes convention: `CONF_`, `GRAM_`, `RULE_`, `UI_`, `UTIL_`, `LEX_`, `AST_`, `SEM_`, `OPT_`, `GEN_`, `RUN_`. | Prefixes documented in Configuration. |

### Phase 0 Gate Conditions
- [ ] All 15 sheets created and visible
- [ ] Calculation mode: Manual
- [ ] Iterative calculation: enabled (1000 iterations, 0.001 change)
- [ ] All sheets except Editor_UI: protected
- [ ] All CONF_ named ranges created
- [ ] Naming prefixes documented
- [ ] Regression tests: Workbook opens without errors

---

## Phase 1: Configuration Layer & Shared Data Standards

**Objective**: Centralize every configurable parameter and define shared data schemas before any compilation logic exists.

| Step | Action | Verification |
|------|--------|--------------|
| **1.1** | In `Configuration`, create a **Global Parameters Table** with named cells for: `CONF_ActiveLanguage`, `CONF_CompileMode` (Debug/Release), `CONF_OptLevel` (0/1/2), `CONF_ParserRecursionLimit` (1000), `CONF_ExportTarget` (Minified/Pretty/Bytecode/JSON), `CONF_DebugBreakpoints` (TRUE/FALSE), `CONF_AutoSaveInterval` (integer), `CONF_PipelineDirty` (boolean). | Every parameter has a value and named reference. |
| **1.2** | In `Documentation`, document the **Token Schema** as defined in Part II. | Schema documented and referenced. |
| **1.3** | In `Documentation`, document the **AST Schema** as defined in Part II. | Schema documented and referenced. |
| **1.4** | In `Documentation`, document the **Diagnostic Schema** as defined in Part II. | Schema documented and referenced. |
| **1.5** | In `Documentation`, document the **Symbol Schema** as defined in Part II. | Schema documented and referenced. |
| **1.6** | In `Documentation`, document the **IR Schema** as defined in Part II. | Schema documented and referenced. |
| **1.7** | Create a **Data Flow Diagram** in `Documentation` showing the full pipeline: Editor → Lexer → Parser → Semantic → Optimizer → IR → Generator → Runtime. | Diagram shows all stages and dependencies. |

### Phase 1 Gate Conditions
- [ ] All configuration named ranges created
- [ ] All schemas documented in Documentation sheet
- [ ] Data flow diagram present
- [ ] No implementation formulas written yet (configuration only)
- [ ] Regression tests: All sheets exist, named ranges resolved

---

## Phase 2: Grammar & Rules Engine

**Objective**: Encode the language syntax, lexical rules, token definitions, and error patterns so every downstream component references a single, swappable definition.

| Step | Action | Verification |
|------|--------|--------------|
| **2.1** | In `Grammar_Def`, build a **Token Category Table** with columns: `Category`, `Regex_Class` (human-readable), `Priority` (integer). Populate: keyword, identifier, operator, literal, delimiter, comment, whitespace. | Table is structured and populated. |
| **2.2** | Build a **Keyword & Operator Table** with columns: `Token` (string), `Category` (from step 2.1), `Precedence` (integer), `Associativity` ("L"/"R"), `Opcode` (integer), `Description`. Include `if`, `else`, `while`, `return`, `function`, `print`, and all operators: `+`, `-`, `*`, `/`, `==`, `!=`, `<`, `>`, `<=`, `>=`, `=`, `&&`, `||`, `!`, `(`, `)`, `{`, `}`, `;`, `,`. | Every keyword and operator exists. |
| **2.3** | Build a **Precedence/Associativity Table** with columns: `Operator`, `Precedence_Level` (integer), `Associativity` ("L"/"R"). List all operators in descending precedence. | All operators have precedence and associativity. |
| **2.4** | In `Rules_Table`, create an **Error Pattern Catalogue** with columns: `Pattern_ID`, `Context`, `Token_Signature` (string of token types), `Severity` (Error/Warning/Info), `Correction_Action` (Insert/Delete/Replace/Reorder), `Correction_Template`, `Confidence_Score` (0-1). Populate at least 10 patterns: missing semicolon, unbalanced braces, undeclared variable, type mismatch, duplicate declaration, malformed if, missing parentheses, unterminated string, illegal character, invalid escape. | Each row defines a specific error pattern. |
| **2.5** | Define workbook-scoped Named Ranges: `GRAM_TokenCategories`, `GRAM_Keywords`, `GRAM_Precedence`, `RULE_ErrorPatterns`. | Names resolved, return full tables. |
| **2.6** | Create a **Language Selection Framework** in `Configuration`: Language Table with columns: `Language_ID`, `Language_Name`, `Grammar_Sheet`, `Token_Category_Table`, `Keyword_Table`, `Error_Pattern_Table`, `Precedence_Table`. Populate with at least one language ("MiniC"). | Switching language updates all references. |

### Phase 2 Gate Conditions
- [ ] All grammar tables populated
- [ ] Error pattern catalogue has 10+ patterns
- [ ] All GRAM_ and RULE_ named ranges defined
- [ ] Language selection framework works
- [ ] Regression tests: Grammar references resolve correctly

---

## Phase 3: Named Function Library (Shared Utilities)

**Objective**: Build reusable LAMBDA functions and utilities that all subsequent pipeline stages will use. Nothing language-specific yet.

| Step | Action | Verification |
|------|--------|--------------|
| **3.1** | Create Named Functions in Name Manager organized by category: `FN_Array_*`, `FN_Tree_*`, `FN_State_*`, `FN_Text_*`, `FN_Diag_*`, `FN_Ser_*`. | All functions appear in Name Manager. |
| **3.2** | **Array Utilities**: `FN_Array_Slice`, `FN_Array_Filter`, `FN_Array_Map`, `FN_Array_Reduce`, `FN_Array_Find`, `FN_Array_IndexOf`, `FN_Array_Unique`, `FN_Array_Flatten`, `FN_Array_Concat`, `FN_Array_Reverse`. | Each function handles empty arrays and edge cases. |
| **3.3** | **Text Utilities**: `FN_Text_Trim`, `FN_Text_Split`, `FN_Text_Join`, `FN_Text_Replace`, `FN_Text_Contains`, `FN_Text_StartsWith`, `FN_Text_EndsWith`, `FN_Text_Escape`, `FN_Text_Unescape`. | Each function returns expected results for edge cases. |
| **3.4** | **Tree Utilities**: `FN_Tree_FindNode`, `FN_Tree_GetChildren`, `FN_Tree_GetParent`, `FN_Tree_GetAncestors`, `FN_Tree_GetDescendants`, `FN_Tree_GetSiblings`, `FN_Tree_WalkPreorder`, `FN_Tree_WalkPostorder`, `FN_Tree_Depth`, `FN_Tree_Subtree`. | Tree functions work with sample adjacency lists. |
| **3.5** | **State Utilities**: `FN_State_Init`, `FN_State_Update`, `FN_State_Get`, `FN_State_GetStack`, `FN_State_Push`, `FN_State_Pop`, `FN_State_CurrentScope`. | State functions maintain and restore state. |
| **3.6** | **Diagnostic Utilities**: `FN_Diag_New`, `FN_Diag_Add`, `FN_Diag_Format`, `FN_Diag_FilterBySeverity`, `FN_Diag_FilterByStage`. | Diagnostic creation and formatting work. |
| **3.7** | **Serialization Utilities**: `FN_Ser_ToJSON`, `FN_Ser_EscapeString`, `FN_Ser_ToHex`, `FN_Ser_EncodeBytecode`. | Serialization produces valid output formats. |
| **3.8** | **Pipeline Validation Utilities**: `FN_Validate_Schema` (checks array matches expected schema), `FN_Validate_NoErrors` (checks for ERROR tokens), `FN_Validate_EmptyInput` (graceful empty handling). | Validation functions catch schema violations. |

### Phase 3 Gate Conditions
- [ ] All utility LAMBDAs defined in Name Manager
- [ ] Each utility has a test case verifying functionality
- [ ] No compiler-specific logic (all utilities are generic)
- [ ] Regression tests: All utilities return expected results
- [ ] Interface freeze: No changes to utility LAMBDA signatures

---

## Phase 4: Editor Surface (Input Layer)

**Objective**: Build the interactive code entry grid that will later display syntax highlighting, diagnostics, and breakpoints.

| Step | Action | Verification |
|------|--------|--------------|
| **4.1** | In `Editor_UI`, allocate **Column A** for line numbers: formula `=SEQUENCE(COUNTA(B:B))`. **Column B** for source code (unlocked, user-editable). **Column C** for error message snippets (formula-driven, hidden normally). **Column D** for breakpoint toggles (unlocked, user enters "B" or numeric). **Column E** for line modification timestamp (formula-driven). | Typing into Column B works; other cells reject edits. |
| **4.2** | Implement **line-count tracker**: `F1` (hidden) = `COUNTA(B:B)`. `F2` (hidden) = `MAX(1, F1)`. These drive dynamic array sizes. | Adding/removing lines changes the count. |
| **4.3** | Set up **row grouping outlines** for code folding: manually group rows that will correspond to block structures. | Outline symbols visible; collapsing works. |
| **4.4** | Create **Editor Configuration Cells**: `G1` = language selector (Data Validation from GRAM_Languages), `G2` = target output format (Data Validation), `G3` = debug mode toggle (checkbox), `G4` = compilation trigger button placeholder. | All configuration cells work and are unlocked. |
| **4.5** | Add **Conditional Formatting** for line numbers: alternating colors, current line highlighting, error background colors based on Diagnostic data. | Line numbers are visually clear; errors highlighted. |
| **4.6** | Implement **hidden metadata columns** (protected) for syntax color IDs, token indices, folding state. | Metadata columns update based on pipeline outputs. |

### Phase 4 Gate Conditions
- [ ] Editor grid accepts user input in Column B only
- [ ] Line numbers auto-populate
- [ ] Configuration cells functional
- [ ] Conditional formatting applied
- [ ] Regression tests: Typing into editor doesn't break workbook
- [ ] Interface freeze: Editor output interface (B2:B1000) frozen

---

## Phase 5: Lexical Analysis Engine

**Objective**: Transform raw source lines into a unified token stream with type, position, and error markers, entirely via formulas.

| Step | Action | Verification |
|------|--------|--------------|
| **5.1** | In `Lexer_Engine`, define output columns matching the Token Schema: `Token_ID`, `Lexeme`, `Type`, `Line`, `Column`, `Length`, `Flags`. Output spills from A2. | Headers present; output range dynamic. |
| **5.2** | Build the **per-line character scanner** LAMBDA: `FN_Lex_ScanLine` takes a source string and returns token descriptors for that line. Implements state machine (normal/string/comment/escape). Splits on operator boundaries using GRAM_Keywords. | `FN_Lex_ScanLine("if x == 5")` returns tokens: `if`(keyword), `x`(identifier), `==`(operator), `5`(literal). |
| **5.3** | Build **comment handling**: comments recorded with full content and positions. Multi-line comments use state carried between lines. | A block comment spanning three lines results in one COMMENT token. |
| **5.4** | Stack line results into a **master token array** using `REDUCE` over source lines. Formula in A2 = `LET(input, Editor_UI!B2:INDEX(Editor_UI!B:B, Editor_UI!F2), ...)`. Processes all lines, produces complete token table. | Changing source and recalculating fills the token stream. |
| **5.5** | Add **error token injection**: illegal characters, unterminated strings, invalid escapes produce tokens with `Type="ERROR"` and `Flags` containing error details. | Typing `"unclosed` produces an ERROR token. |
| **5.6** | Implement **whitespace and comment filtering** for downstream: create filtered token stream (comments and whitespace removed) referenced by later stages. | Parser receives only meaningful tokens. |
| **5.7** | Add **diagnostic output**: on a separate range, output lexical diagnostic rows with full details. | Lexical errors recorded and displayable on Editor_UI. |

### Phase 5 Gate Conditions
- [ ] Lexer produces tokens matching Token Schema
- [ ] `FN_Lex_ScanLine` test cases pass
- [ ] Error token injection works for malformed input
- [ ] Filtered token stream available
- [ ] Lexical diagnostics output correctly
- [ ] Regression tests: Previously working tokens still parse correctly
- [ ] Interface freeze: Token stream output interface frozen

---

## Phase 6: AST Generator (Parser)

**Objective**: Consume the token array and produce a full Abstract Syntax Tree as an adjacency list, using chunked parsing and iterative trampolining to bypass recursion limits.

| Step | Action | Verification |
|------|--------|--------------|
| **6.1** | In `AST_Generator`, define the **AST Node Table** columns matching the AST Schema. Output spills from A2. | Headers exist; dynamic output area ready. |
| **6.2** | Create the top-level **module parser** LAMBDA: `FN_AST_ParseModule`. Takes token array, splits into top-level statements by finding statement boundaries. | `print(42);` produces PROGRAM node with child CALL_EXPR. |
| **6.3** | Implement the **chunked iterative parser**: each statement parsed independently using stack-based algorithm. Parser state contains: `[token_index, current_node, expected_next, scope_stack, node_list]`. Walks token array guided by GRAM_Precedence and GRAM_Keywords. **No recursion**. | A deeply nested expression with 100 parentheses levels parses without errors. |
| **6.4** | Build helper LAMBDAs: `FN_AST_Lookahead` (peeks ahead), `FN_AST_Consume` (advances), `FN_AST_Expect` (checks and consumes), `FN_AST_AddNode` (appends node). | Unit tests produce correct node sequences. |
| **6.5** | Implement **precedence climbing for expressions**: using GRAM_Precedence table, parse expressions with correct precedence and associativity. | `a + b * c` parses as `Add(a, Mul(b, c))`. |
| **6.6** | Implement **scope management**: on `{...}` blocks, allocate new Scope_ID, push/pop scope stack. Children inherit current scope. | Two functions with variable `x` have different Scope_IDs. |
| **6.7** | Add **synthetic module node linking**: create PROGRAM node whose children are statement roots. Ensure parents appear before children. | AST is a valid tree; Parent_IDs consistent. |
| **6.8** | Implement **parse recovery**: when encountering unexpected tokens, insert error nodes with recovery suggestions. Never terminate parsing. | Malformed input produces AST with ERROR nodes. |
| **6.9** | Create an **AST visualization helper** using ASCII art via formulas. | Easy visual inspection of parse tree. |

### Phase 6 Gate Conditions
- [ ] Parser produces AST matching AST Schema
- [ ] Precedence climbing works correctly
- [ ] Scope management works correctly
- [ ] Parse recovery handles malformed input
- [ ] No recursion used (all iterative)
- [ ] Regression tests: All previously parsed programs still parse correctly
- [ ] Interface freeze: AST output interface frozen

---

## Phase 7: Symbol Table & Semantic Analysis

**Objective**: Build symbol tables from the AST, perform semantic checks, and produce diagnostics.

| Step | Action | Verification |
|------|--------|--------------|
| **7.1** | In `Symbol_Table`, define output columns matching the Symbol Schema. Output spills from A2. | Headers present. |
| **7.2** | Build a **scope tree walker** LAMBDA: `FN_Sym_BuildScopeTree` traverses AST, creates scope nodes, populates with declarations. Returns symbol table and Node_ID → Scope_ID map. | Symbols correctly assigned to enclosing scopes. |
| **7.3** | Implement **symbol table population**: for each declaration node, add entry with name, type, scope. Handle duplicate declaration detection. | Duplicate declarations flagged as errors. |
| **7.4** | Implement **reference resolution**: for each identifier reference, find declaration by searching enclosing scopes. Link reference to declaration node. | Undefined variables flagged as errors. |
| **7.5** | In `Diagnostics` sheet, output semantic diagnostics matching Diagnostic Schema. | Semantic errors appear in diagnostics table. |
| **7.6** | Implement **type inference**: for each expression, infer type based on operators and sub-expressions. Track unknowns. | Type mismatches are flagged. |
| **7.7** | Detect **unused variables**, **dead declarations**, and **unreachable code**. Generate warnings. | Warnings appear with lower severity. |

### Phase 7 Gate Conditions
- [ ] Symbol Table matches Symbol Schema
- [ ] Scope tree walker works correctly
- [ ] Reference resolution works
- [ ] Type inference works for all expressions
- [ ] Diagnostics output correctly
- [ ] Regression tests: All previously correct programs still analyze correctly
- [ ] Interface freeze: Symbol Table and Diagnostics output interfaces frozen

---

## Phase 8: Auto-Correct & Refactoring Engine

**Objective**: Use diagnostics and error patterns to generate repair suggestions, preview them, and allow user acceptance.

| Step | Action | Verification |
|------|--------|--------------|
| **8.1** | In `Auto_Correct`, set up a **Repair Options Table** with columns: `Fix_ID`, `Error_ID`, `Action_Type` (Insert/Delete/Replace/Reorder), `Action_Detail`, `Preview_Text`, `Confidence`. | Headers ready; output spills. |
| **8.2** | Build the **repair generation engine** LAMBDA: `FN_Fix_GenerateCandidates`. For each diagnostic, query RULE_ErrorPatterns for matching patterns, generate candidate repairs, assign confidence. | Missing semicolon produces "Insert ; at line X" with confidence 0.95. |
| **8.3** | Implement **context-aware repairs**: candidates consider surrounding tokens to avoid breaking adjacent code. | A fix that would create invalid syntax is rejected or demoted. |
| **8.4** | Build the **preview engine** `FN_Fix_Preview`: applies each candidate repair, returns resulting line text. | Preview matches expected corrected line. |
| **8.5** | Wire repair suggestions to `Editor_UI` **in-cell dropdowns**: Column C (error preview) uses Data Validation list pointing to dynamic named range of applicable suggestions. | Clicking a cell in Column C shows dropdown of fix options. |
| **8.6** | Implement **User Acceptance Layer**: allow accept, reject, compare, undo for each fix. Create "Apply Fix" button (Office Script) that reads selected fix and applies to Column B. | Choosing a fix and clicking apply repairs the code. |
| **8.7** | Build the **formatting & indentation pass** `FN_Fix_Reformat`: using AST's scope depth, adjust leading whitespace and brace placement. | Code automatically indented correctly. |
| **8.8** | Implement **refactoring framework**: rename, extract, inline, scope-safe edits. Each is a LAMBDA operating on AST. | Renaming a variable updates all references. |

### Phase 8 Gate Conditions
- [ ] Repair options generated correctly
- [ ] Context-aware repairs work
- [ ] Preview engine produces accurate previews
- [ ] UI dropdowns show repair options
- [ ] Apply Fix button works
- [ ] Reformatting works correctly
- [ ] Regression tests: Previously generated fixes still work
- [ ] Interface freeze: Auto-Correct outputs frozen

---

## Phase 9: Optimization Engine

**Objective**: Transform the AST to improve runtime efficiency, performing constant folding, dead code elimination, and tail-call marking.

| Step | Action | Verification |
|------|--------|--------------|
| **9.1** | In `Optimiser`, set up a **New AST Table** identical to original AST structure. Output spills from A2. | Columns match original AST schema. |
| **9.2** | Implement **Constant Folding**: LAMBDA tree-walker identifies subtrees with all literal leaves and known operators. Computes result using mapping function (e.g., `+` → `SUM`, `*` → `PRODUCT`). Replaces subtree with single literal node. | `3 + 4 * 2` collapses to Literal(11). |
| **9.3** | Implement **Dead Code Elimination**: identify conditional branches with literal TRUE/FALSE conditions. If literal FALSE, remove entire branch; if TRUE, remove alternate. Also remove statements after unconditional RETURN. | `if (0) { x = 1; }` removed entirely. |
| **9.4** | Implement **Simplification**: convert high-level constructs to simpler equivalents (e.g., `if (x) return true; else return false;` → `return x;`). | Complex conditionals simplified. |
| **9.5** | Implement **Tail-Call Recognition**: LAMBDA traverses function bodies, marks recursive calls in tail position. Add `Metadata` flag "TailCall" to optimized AST. | Recursive function with `return f(x-1)` marks call as tail. |
| **9.6** | Implement **Lowering**: convert high-level constructs (for-loops to while-loops, complex expressions to simple instructions) for easier code generation. | High-level constructs expressed in lower-level terms. |
| **9.7** | Validate optimized AST represents semantically equivalent program by comparing token ranges and node types against original. | Test suite yields expected optimized tree structures. |

### Phase 9 Gate Conditions
- [ ] Constant folding works correctly
- [ ] Dead code elimination works
- [ ] Simplification works
- [ ] Tail-call recognition works
- [ ] Lowering works
- [ ] Optimized AST is semantically equivalent to original
- [ ] Regression tests: All previously optimized code still correct
- [ ] Interface freeze: Optimized AST output frozen

---

## Phase 10: Intermediate Representation & Code Generation

**Objective**: Introduce a language-neutral IR between AST and final outputs, then generate target formats.

| Step | Action | Verification |
|------|--------|--------------|
| **10.1** | In `Output_Binary`, define the **IR Table** columns matching the IR Schema. Output spills from A2. | IR table has consistent format. |
| **10.2** | Build the **IR generator** LAMBDA: `FN_IR_Generate`. Traverses optimized AST, emits linear sequence of IR instructions. | AST of `print(1 + 2)` produces: LOAD 1, LOAD 2, ADD, CALL print. |
| **10.3** | Create the **Target Selector** cell on `Editor_UI` (Data Validation: "Minified"/"Pretty"/"Bytecode"/"JSON"). Formulas reference this to switch output. | Cell dropdown works; outputs change when selection changes. |
| **10.4** | Implement **Minified Source Target** `FN_Gen_Minified`: walks AST, emits lexemes, suppresses comments and whitespace, applies symbol compression. Output single cell containing minified string. | `x = 5; //comment` becomes `a1=5;`. |
| **10.5** | Implement **Pretty Source Target** `FN_Gen_Pretty`: walks AST, emits lexemes with indentation and whitespace. Preserves comments. | Output is well-formatted, readable source. |
| **10.6** | Implement **Bytecode Target** `FN_Gen_Bytecode`: uses IR to generate linear sequence of bytecode instructions. | AST of `print(1+2)` yields bytecode sequence. |
| **10.7** | Implement **JSON AST Target** `FN_Gen_JSON`: walks AST, builds recursive JSON string representation. Output valid JSON in one cell. | Output validates as proper JSON matching AST. |
| **10.8** | Implement **Symbol Compression & Export Map**: generate two-column table (original name → compressed name) alongside output. | Table maps all identifiers correctly. |
| **10.9** | Set up **clipboard-ready cell**: ensure final output in a single cell that can be copied easily. | Copy cell, paste into text editor, content correct. |

### Phase 10 Gate Conditions
- [ ] IR generated correctly for all AST nodes
- [ ] All four output targets work correctly
- [ ] Symbol compression works
- [ ] Clipboard-ready output available
- [ ] Regression tests: All targets produce correct output for test programs
- [ ] Interface freeze: IR and Generation outputs frozen

---

## Phase 11: Runtime Inspector & Debugging

**Objective**: Simulate execution of the generated code to provide breakpoints, variable watch, and call stack visualization.

| Step | Action | Verification |
|------|--------|--------------|
| **11.1** | In `Runtime_Inspector`, design a **Program State Table** with columns matching Runtime Schema. Fixed-size table (e.g., 500 rows) for step-by-step simulation. | Table ready; headers present. |
| **11.2** | Build the **Execution Model** with stack, frames, memory, control flow. Create `FN_Runtime_Init` to initialize state, `FN_Runtime_Step` to advance one instruction. | Basic program (`x=2+3;`) executes and updates state. |
| **11.3** | Implement **Environment (Variable Store)**: dynamic table (`Env_Table`) mapping variable names (per scope) to current values. Each step updates this table. | After step 3, `x` is 5 in environment. |
| **11.4** | Build the **Simulation Stepper** using `REDUCE`: starting from initial state, repeatedly apply operations at PC, updating stack and environment. Outputs one row per execution step. | Simple program produces trace showing stack changes. |
| **11.5** | Implement **Breakpoint Interception**: stepper checks "breakpoint" column derived from `Editor_UI` Column D. When PC corresponds to marked line, simulation pauses (stops generating further steps). Output range stops expanding; last row shows paused state. | Placing "B" on a line stops trace at that line. |
| **11.6** | Build a **Call Stack Visualization**: dynamic tree listing function calls with arguments and local variables. Derived from simulation state and AST scope nesting. | During `factorial(3)`, stack shows nested calls. |
| **11.7** | Implement a **Watch Window**: user-editable list of expressions (e.g., `x*2`) in a column. Inspector evaluates them against current environment using `FN_Runtime_EvalWatch`. | Typing `x+1` in watch cell displays 6 when `x` is 5. |
| **11.8** | Enable **iterative calculation for loops**: stepper relies on iterative calculation, where each recalculation advances state by one step until break condition. Use helper "tick" cell with circular reference. | Setting breakpoint and pressing F9 repeatedly steps through program. |

### Phase 11 Gate Conditions
- [ ] Runtime initializes correctly
- [ ] Stepping works for simple programs
- [ ] Breakpoints pause execution
- [ ] Call stack visualizes correctly
- [ ] Watch expressions evaluate correctly
- [ ] Iterative stepping works with F9
- [ ] Regression tests: Runtime behavior matches expected
- [ ] Interface freeze: Runtime outputs frozen

---

## Phase 12: Documentation Generation

**Objective**: Extract documentation from source code and generate formatted outputs.

| Step | Action | Verification |
|------|--------|--------------|
| **12.1** | In `Documentation` sheet, implement **comment extraction**: LAMBDA walks AST and token stream to find comment tokens. Extract doc-comments (`//!` or `///`). | Comments correctly identified and extracted. |
| **12.2** | Build a **documentation model**: for each function declaration, collect: name, parameters, return type, doc-comment, examples. Organize into structured table. | Documentation model contains all relevant metadata. |
| **12.3** | Implement **Markdown generation** `FN_Doc_Markdown`: for each documented item, generate formatted markdown. Output single cell with markdown text. | Markdown renders correctly when pasted into markdown viewer. |
| **12.4** | Implement **PDF layout** support: using Excel's print layout, design printable Documentation sheet. Add page breaks, headers, footers. | Documentation prints as clean PDF. |
| **12.5** | Add **Documentation Export** button (Office Script) copies markdown to clipboard or triggers PDF generation. | Clicking export produces usable document. |

### Phase 12 Gate Conditions
- [ ] Comments extracted correctly
- [ ] Documentation model built correctly
- [ ] Markdown generation works
- [ ] PDF layout works
- [ ] Export button works
- [ ] Regression tests: Documentation generation consistent
- [ ] Interface freeze: Documentation outputs frozen

---

## Phase 13: History, Recovery & State Management

**Objective**: Implement versioning, undo, and recovery mechanisms.

| Step | Action | Verification |
|------|--------|--------------|
| **13.1** | Create `History_Archive` sheet with columns: `Timestamp`, `Snapshot_ID`, `Code_Snapshot` (text), `AST_Snapshot` (JSON), `Symbol_Table_Snapshot` (JSON), `User` (optional). | Archive table ready. |
| **13.2** | Implement **Snapshot Engine** `FN_History_Snapshot`: captures current state of Editor_UI Column B, stores in History_Archive. Triggered on demand or automatically. | Every compilation saves new entry. |
| **13.3** | Implement **Logical Undo** `FN_History_Undo`: reverts Editor_UI Column B to most recent snapshot. | Applying fix, clicking undo restores previous state. |
| **13.4** | Implement **Version History**: table showing all snapshots with timestamps, allowing selection of any version to restore. | Users can restore any saved version. |
| **13.5** | Implement **Recovery Tools**: on workbook open, check for corruption and offer to restore from last valid snapshot. | Corrupted workbook triggers recovery flow. |

### Phase 13 Gate Conditions
- [ ] Snapshots captured correctly
- [ ] Undo works correctly
- [ ] Version history display works
- [ ] Recovery tools work
- [ ] Regression tests: History operations consistent
- [ ] Interface freeze: History outputs frozen

---

## Phase 14: Integration & Interaction Wiring

**Objective**: Wire up all sheets into a seamless reactive pipeline, add user-facing triggers, and finalize user experience.

| Step | Action | Verification |
|------|--------|--------------|
| **14.1** | **Wire dependencies**: On each pipeline sheet, input sources reference previous sheet outputs. Ensure all formulas are non-volatile using `IF` short-circuits where possible. | Manual recalc (`F9`) propagates changes from code entry to final output. |
| **14.2** | **"Compile" Button**: Add Office Script that triggers recalculation of pipeline. Attach to shape or button on `Editor_UI`. Script copies final output to designated cell. | Pressing button updates all pipeline outputs. |
| **14.3** | **Auto-Fix Application Integration**: Office Script that, when user selects fix from dropdown, reads preview and pastes it into corresponding code cell. Add "Apply Selected Fix" button. | Clicking button repairs code; error resolved on next compile. |
| **14.4** | **Multi-Workbook Support**: allow importing code from other workbooks; set up external references. | Code from other workbooks can be imported. |
| **14.5** | **Shared Projects**: support collaboration by allowing multiple users to work on same workbook (Excel Online). | Multiple users can edit Editor_UI simultaneously. |

### Phase 14 Gate Conditions
- [ ] All dependencies wired correctly
- [ ] Compile button works
- [ ] Auto-fix application works
- [ ] Multi-workbook import works
- [ ] Collaboration works in Excel Online
- [ ] Regression tests: End-to-end pipeline works
- [ ] Interface freeze: All integration interfaces frozen

---

## Phase 15: Performance Layer

**Objective**: Add performance optimizations after the full pipeline works correctly. **Explicitly deferred until now.**

| Step | Action | Verification |
|------|--------|--------------|
| **15.1** | Implement **Dirty-Range Detection**: track which lines have changed since last compilation. Only process changed lines in pipeline. | Editing one line and compiling is noticeably faster. |
| **15.2** | Implement **Incremental Compilation**: only reparse changed functions/modules, reuse previous results. | Large files with small edits compile quickly. |
| **15.3** | Implement **Function-Level Parsing**: parse functions independently, not entire file at once. | Large files processed in manageable chunks. |
| **15.4** | Implement **Token Streaming**: process tokens as stream rather than materializing entire array. | Very large files processed without memory issues. |
| **15.5** | Implement **AST Chunking**: store AST in chunks, process only required chunks. | Deeply nested structures handled efficiently. |
| **15.6** | Implement **Cached Results**: cache lexical and syntactic analysis results for unchanged code. | Repeated compilations are faster. |
| **15.7** | Implement **Memory Reduction**: use compact data structures; avoid unnecessary metadata. | Memory usage stable for large files. |
| **15.8** | Implement **Spill Storage**: use spill ranges efficiently; avoid redundant computations. | Large outputs generated without degradation. |

### Phase 15 Gate Conditions
- [ ] Dirty-range detection works
- [ ] Incremental compilation works
- [ ] Function-level parsing works
- [ ] Token streaming works
- [ ] AST chunking works
- [ ] Cached results work
- [ ] Memory reduction works
- [ ] Spill storage works
- [ ] Regression tests: All performance improvements preserve correctness

---

## Phase 16: Security & Protection

**Objective**: Protect the workbook, formulas, and sensitive data.

| Step | Action | Verification |
|------|--------|--------------|
| **16.1** | Implement **Sheet Protection**: lock all sheets except `Editor_UI` code and breakpoint columns. Hide formulas by checking "Hidden" in protection settings. | User cannot accidentally delete pipeline logic. |
| **16.2** | Implement **Formula Protection**: protect named formulas from modification; hide them. | Named LAMBDA functions not visible to casual users. |
| **16.3** | Implement **Input Sanitization**: validate all user inputs; reject dangerous characters or sequences. | Attempting to enter problematic characters blocked. |
| **16.4** | Implement **Error Isolation**: wrap all pipeline stages in `IFERROR` to prevent failures from cascading. | Syntax error produces clear error message in UI, not `#CALC!`. |
| **16.5** | Implement **Integrity Verification**: validate intermediate data structures and detect corruption early. | Corrupted intermediate data triggers diagnostic. |

### Phase 16 Gate Conditions
- [ ] Sheet protection works
- [ ] Formula protection works
- [ ] Input sanitization works
- [ ] Error isolation works
- [ ] Integrity verification works
- [ ] Regression tests: All protected features still accessible by pipeline

---

## Phase 17: Extensibility Framework

**Objective**: Enable future languages and outputs.

| Step | Action | Verification |
|------|--------|--------------|
| **17.1** | **Language Plug-in Architecture**: separate language definitions from engine logic. New languages added by extending Configuration language table. | Adding new language requires only configuration changes. |
| **17.2** | **Compiler Pass Framework**: allow optimization and analysis passes to be added or reordered declaratively. | New passes can be inserted without modifying existing ones. |
| **17.3** | **Rule Extensions**: support user-defined diagnostics, formatting rules, and repair patterns. | Users can add custom error patterns to RULE_ErrorPatterns. |
| **17.4** | **Future Target Formats**: provide consistent mechanism for adding new backends without changing existing emitters. | New output formats added by creating new emitter LAMBDA. |

### Phase 17 Gate Conditions
- [ ] Language plugin architecture works
- [ ] Compiler pass framework works
- [ ] Rule extensions work
- [ ] Future target format support works
- [ ] Regression tests: Extensions preserve existing functionality

---

## Phase 18: Final System Validation

**Objective**: Before considering project complete, validate entire pipeline as integrated system.

| Step | Action | Verification |
|------|--------|--------------|
| **18.1** | Verify each worksheet independently: all formulas return expected results for test inputs. | Each sheet validates independently. |
| **18.2** | Validate every shared data contract: all sheets consume and produce standardized structures. | Data contracts consistent across all stages. |
| **18.3** | Test end-to-end compilation from source to artifact for each target format. | All targets produce correct output. |
| **18.4** | Confirm parser recovery under malformed input: parser never terminates; error nodes generated. | Malformed input produces AST with ERROR nodes. |
| **18.5** | Confirm semantic analysis and auto-correction interactions: all errors detected, fix candidates generated. | Semantic errors diagnosed and fixable. |
| **18.6** | Verify optimization preserves semantics: optimized code produces same outputs as unoptimized. | Optimization tests pass. |
| **18.7** | Validate every export target: Minified, Pretty, Bytecode, JSON all produce valid outputs. | All targets produce correct, usable outputs. |
| **18.8** | Stress-test workbook size, formula depth, recalculation: large files (1000+ lines) compile without errors. | Performance acceptable for large files. |
| **18.9** | Test protection, recovery, and snapshot mechanisms: all work as expected. | Protection, recovery, snapshots function correctly. |
| **18.10** | Verify language extensibility by introducing at least one additional grammar. | New language parsed and compiled correctly. |

### Phase 18 Gate Conditions
- [ ] All validation steps pass
- [ ] End-to-end compilation works for all targets
- [ ] Stress tests pass
- [ ] Recovery and snapshot tests pass
- [ ] Extensibility tests pass
- [ ] Final regression tests: All existing functionality preserved

---

# Part IV: Critical Implementation Decisions That Minimize Friction

| Decision | Rationale |
|----------|-----------|
| **Lexer state machine as LAMBDA** | Isolates tokenization, testable, reusable for multiple languages |
| **AST as adjacency list** | Excel-friendly flat structure, easy to filter and traverse, avoids deep nesting |
| **Iterative trampolining for parser** | Bypasses recursion limits; handles deeply nested structures |
| **IR between AST and generation** | Decouples optimization from serialization; adding outputs trivial |
| **Configuration layer before all else** | All parameters in one place; no hardcoded values |
| **Dependency framework with no backward references** | Prevents circular dependencies; independent testing |
| **Error handling at every stage** | Single syntax error doesn't cascade into workbook-wide failure |
| **Performance optimizations deferred to Phase 15** | Prevents premature optimization; ensures correctness first |
| **Formal gates after every phase** | Prevents building on unstable foundation; eliminates rework |
| **Utility library before any compiler logic** | No duplication; all functions reusable |

---

# Part V: Implementation Success Metrics

## Phase Completion Criteria

| Metric | Target | Measurement |
|--------|--------|-------------|
| **Phase Gate Compliance** | 100% | All gate conditions checked and verified |
| **Regression Test Pass Rate** | 100% | All tests pass before proceeding |
| **Interface Stability** | No changes to frozen interfaces | Interface freeze enforced |
| **Error Recovery** | No `#CALC!` or `#VALUE!` in production | All errors caught by IFERROR |
| **Zero Recursion** | No LAMBDA self-reference in core logic | All iterators use REDUCE/SCAN |
| **Configuration Centralization** | 100% of config values in Configuration | No hardcoded values in formulas |

---

## Final Success Criteria

| Metric | Target | Measurement |
|--------|--------|-------------|
| **End-to-End Compilation** | Successful for all test programs | All targets produce correct output |
| **Parser Recovery** | 100% of malformed inputs produce AST with ERROR nodes | Never terminates on malformed input |
| **Semantic Analysis** | All errors detected with valid diagnostics | 100% of test errors caught |
| **Auto-Correction** | 90%+ of common errors fixable | Candidate generation with high confidence |
| **Optimization** | Semantic equivalence preserved | Outputs match unoptimized for test programs |
| **Runtime** | Breakpoints, watch, stepping work | Interactive debugging functional |
| **Performance** | 1000+ lines compile in < 30 seconds | Acceptable for large files |
| **Extensibility** | New language added with only configuration changes | Additional grammar works |

---

# Summary: Why This Ordering Minimizes Implementation Friction

This plan follows the **dependency graph** rather than a feature list:

| Principle | How It's Applied |
|-----------|------------------|
| **Stable foundations first** | Workbook architecture, configuration, shared schemas, and utilities establish consistent contracts before any compiler logic |
| **Parsing before analysis** | Lexer and parser produce AST before any analysis or optimization |
| **Analysis before correction** | Semantic analysis identifies issues before auto-correction attempts fixes |
| **Optimization before generation** | Optimized AST feeds code generation |
| **Runtime after stable IR** | Simulation and debugging depend on stable Intermediate Representation |
| **Cross-cutting concerns last** | Performance tuning, security, collaboration, and extensibility deferred until functional pipeline complete |
| **Formal gates between every phase** | Prevents building on unstable foundation; eliminates rework |
| **Interface freezes** | Downstream phases rely on stable, documented interfaces |
| **Regression testing** | Existing functionality preserved as system grows |

**The result**: An implementation path where each phase introduces a single layer of capability, remains independently testable, minimizes rework, and leaves the workbook in a working, testable state before the next subsystem begins.