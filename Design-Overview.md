# Architecture Overview

The server follows a three-layer architecture that separates protocol concerns from business logic and shared utilities.

| Layer      | Responsibility                                                                                                                                              |
| ---------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Routes** | Thin facades registering tools with FastMCP, validating parameters, and dispatching to the tools layer. Each module exports a `register(mcp)` function.     |
| **Tools**  | Core business logic handling all Excel I/O, computation, and data manipulation. Returns structured dicts or Pydantic models. Has no MCP protocol awareness. |
| **Utils**  | Shared helpers for file path validation, workbook loading/saving, sheet access, range validation, logging, and expression validation.                       |

Supporting layers sit alongside this core:

- **Models** — Pure data shapes (Pydantic BaseModel for inputs, TypedDict for outputs) whose field descriptions auto-generate JSON Schema for MCP tool definitions.
- **Prompts** — 20 workflow recipes (PromptSpec dataclasses) guiding the AI through multi-tool sequences safely.
- **Resources** — Two read-only MCP resources for sheet listing and data preview.

The design philosophy is stateless, single-responsibility, and composition-first. Each layer depends only on the layer below it.

```mermaid
flowchart LR
    A[MCP Client] -->|JSON-RPC via stdio| B[FastMCP Handler]
    B --> C[Route Layer]
    C -->|validate + dispatch| D[Tools Layer]
    D -->|load/save/validate| E[Utils Layer]
    E -->|read/write| F[openpyxl / pandas + calamine]
    C -.->|schema from| G[Models Layer]
```

# Transport & Protocol

The server uses JSON-RPC over stdio. The MCP client spawns the server as a subprocess and communicates via pipes — stdin for requests, stdout for responses. No network ports are opened, no HTTP overhead exists, and no authentication surface is exposed. Logging is directed exclusively to stderr, keeping stdout reserved for protocol messages [1][2].

# Tool Organisation

## Dispatcher Pattern

Rather than exposing dozens of granular tools, related operations are consolidated behind action-discriminated dispatchers. A single tool function accepts an `action` parameter and dispatches internally (e.g., `chart(action="create"|"delete"|"list")`). This reduces tool discovery noise for AI clients whilst maintaining fine-grained functionality [8].

The server registers 66 MCP tools in total: 22 dispatcher tools (listed below) and 44 simple tools. The table below enumerates each dispatcher, the name of its discriminating parameter, and its complete set of valid actions.

| Tool                | Parameter | Actions                                                                                                                               |
| ------------------- | --------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| read_cells          | mode      | single, range, chunked                                                                                                                |
| write_cells         | mode      | single, range, series, merge, unmerge                                                                                                 |
| chart               | action    | create, delete, list, add_series, set_axes, trendline, combo, data_labels, legend, update                                             |
| csv_ops             | action    | preview, to_xlsx, to_csv                                                                                                              |
| time_value_calc     | operation | fv, pv, nper, rate, depreciation, irr                                                                                                 |
| formula_write       | action    | set, batch, fill, auto_sum                                                                                                            |
| formula_audit       | action    | value, errors, precedents, dependents, list                                                                                           |
| protection          | action    | protect_sheet, unprotect_sheet, protect_cells, protect_workbook, unprotect_workbook                                                   |
| data_validation     | action    | dropdown, numeric, date, remove, formula                                                                                              |
| doc_properties      | action    | get, set_calc_mode                                                                                                                    |
| conditional_format  | action    | apply, highlight, formula_rule, remove, top_bottom, above_below_average, list                                                         |
| comment             | action    | add, read, delete, list                                                                                                               |
| hyperlink           | action    | add, read, delete, list                                                                                                               |
| scenario            | action    | add, list, apply                                                                                                                      |
| named_range         | action    | list, create, delete, update                                                                                                          |
| table               | action    | create, list, resize, totals, data, convert_to_range                                                                                  |
| multi_file          | action    | aggregate, filter, validate, compare                                                                                                  |
| sheet_management    | action    | rename, delete, copy, hide, unhide, tab_color, move                                                                                   |
| worksheet_view      | action    | freeze, auto_filter, set_gridlines                                                                                                    |
| worksheet_structure | action    | insert_rows, delete_rows, insert_cols, delete_cols, set_row_height, set_col_width, group_rows, group_cols, ungroup_rows, ungroup_cols |
| worksheet_print     | action    | set_print_area, set_page_setup, set_print_titles, add_page_break, remove_page_break                                                   |
| worksheet_transfer  | action    | copy_range_across, copy_sheet_across, merge_workbooks, stack_sheets                                                                   |

## Fifteen Domains

| #   | Domain               | Scope                                                                                |
| --- | -------------------- | ------------------------------------------------------------------------------------ |
| 1   | Workbook Management  | Create, metadata, sheet summaries, multi-sheet writes, sheet lifecycle               |
| 2   | Cell Operations      | Read/write cells and ranges, clear, copy, find/replace, transpose, merge/unmerge     |
| 3   | Formatting           | Font, fill, borders, alignment, number format, auto-fit, named styles                |
| 4   | Formulas             | Write formulas, fill series, auditing, discovery                                     |
| 5   | Charts               | Create, delete, list, series, axes, trendlines, combo charts, data labels            |
| 6   | Worksheet Operations | Freeze, zoom, column width, row height, hide/show, print setup, cross-sheet transfer |
| 7   | Data Analysis        | Sort, filter, aggregate, statistics, duplicates, VLOOKUP, subtotals, profiling       |
| 8   | Pivot & ETL          | Pivot tables, unpivot, merging, computed columns, deduplication                      |
| 9   | Financial            | Amortisation, DCF, budget variance, ratios, break-even, sensitivity, goal-seek       |
| 10  | Data Cleaning        | Column splitting, multi-op cleaner, date parsing, CSV import/export                  |
| 11  | Statistical          | OLS regression, exponential smoothing, constrained optimisation, correlation         |
| 12  | Governance           | Sheet/workbook protection, data validation, conditional formatting                   |
| 13  | Metadata             | Comments, hyperlinks, scenarios, named ranges, Excel tables                          |
| 14  | Multi-File           | Cross-workbook aggregation, filtering, validation, structural diff                   |
| 15  | Custom Code & Images | Sandboxed Python execution for DataFrame transforms, image insertion                 |

## ToolAnnotations

Read-only tools are annotated with `readOnlyHint=True`, allowing MCP clients to auto-approve them without user confirmation. Mutating tools use default annotations (destructive hint).

## Prompt-Driven Workflow Recipes

Twenty built-in prompts act as multi-step recipes guiding the AI through complex workflows (e.g., safe transforms, data governance). Each returns a structured instruction string with explicit step sequences and constraints. This shifts workflow knowledge into the server rather than relying on the client's reasoning.

# Data Modelling

The server employs a dual-type system [6]:

| Concern      | Mechanism          | Rationale                                                                                                   |
| ------------ | ------------------ | ----------------------------------------------------------------------------------------------------------- |
| Tool inputs  | Pydantic BaseModel | Runtime validation, type coercion, defaults, Field descriptions become JSON Schema for MCP tool definitions |
| Tool outputs | TypedDict          | Lightweight, no serialisation overhead, optional keys via `total=False`                                     |
| Shared types | Common module      | `CellScalar`, `Literal` enumerations imported by all model files                                            |

The approach favours composition over inheritance — no model hierarchies exist. Pydantic Field descriptions are the primary mechanism for communicating parameter semantics to AI clients via the MCP protocol's JSON Schema surface.

# Response Contract

There is no universal response envelope — tools do not wrap their output in a common status/error structure. Errors are communicated exclusively via exceptions, not error dictionaries. FastMCP serialises uncaught exceptions into MCP-level error responses automatically. The dominant exception type is `ValueError`, raised for invalid parameters, unrecognised column names, and file validation failures. File-not-found and permission errors propagate directly as their native Python exception types.

Tools return one of four shapes depending on their purpose:

| Shape          | When used                                                                | Notes                                                                                                                                                                                                                                        |
| -------------- | ------------------------------------------------------------------------ | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Plain string   | The majority of mutating tools                                           | A plain string always signals success (e.g. "Cell B2 in 'Sheet1' set to 42.")                                                                                                                                                                |
| Pydantic model | Read-only inspection tools such as workbook metadata and sheet summaries | Serialised to dicts by FastMCP; workbook metadata includes file path, sheet list with row/column bounds, active sheet, and named ranges                                                                                                      |
| Ad-hoc dict    | Data-access and computation tools                                        | `read_range` always includes a `truncated` boolean to signal row-cap enforcement; `goal_seek` always includes `converged` (bool) and `iterations` (int); `loan_amortization` includes `truncated` conditionally when the schedule is clipped |
| List           | Enumeration tools such as chart and table listing                        | Returns plain lists of typed dicts                                                                                                                                                                                                           |

The `execute_custom_code` tool applies special serialisation logic to its return value. DataFrames are normalised to a structured dict containing type, shape, column names, and row data (or a preview marker for results exceeding 50 rows). NumPy scalars and arrays are coerced to native Python types. Any unrecognised return value is converted to a string.

# Dual-Engine Read Strategy

The server uses two Excel engines for distinct purposes [3][4][7]:

| Engine          | Role                                                 | Rationale                                         |
| --------------- | ---------------------------------------------------- | ------------------------------------------------- |
| python-calamine | Primary read engine for DataFrame operations         | Rust-based, 3–5× faster than openpyxl for reads   |
| openpyxl        | All mutation operations (write, format, chart, etc.) | Full workbook manipulation; calamine is read-only |

When calamine is unavailable, the server falls back transparently to openpyxl as the pandas read engine.

# Sandboxing & Security

The server implements defence-in-depth across three areas.

```mermaid
flowchart TB
    Input[Incoming Tool Call] --> FileSystem

    subgraph FileSystem["File System Controls"]
        EW[Extension whitelist: .xlsx .xls .csv .xlsm]
        DA[Directory allow-list via EXCEL_MCP_ALLOWED_DIRS]
        RL[Row limits: 10k read / 50k write]
    end

    FileSystem --> Workbook

    subgraph Workbook["Workbook Handling"]
        VP[validate_file_path]
        LS[load_workbook_safe / save_workbook_safe]
        VBA[Automatic VBA preservation for .xlsm]
    end

    Workbook --> Decision{execute_custom_code?}
    Decision -->|Yes| CustomCode
    Decision -->|No| ToolExec[Standard Tool Execution]

    subgraph CustomCode["Custom Code Execution Sandbox"]
        direction TB
        L1["Layer 1: AST Static Analysis"]
        L2["Layer 2: Restricted Execution Namespace"]
        L3["Layer 3: Expression Validator"]
        L1 -->|code passes| L2
        L2 -->|safe builtins only| Exec[Sandboxed exec]
        L3 -->|arithmetic only| Eval[Safe eval]
    end
```

## File System Access Control

- **Extension whitelist** — Only `.xlsx`, `.xls`, `.csv`, and `.xlsm` files are accepted. All others are rejected at the validation layer.
- **Directory allow-list** — The `EXCEL_MCP_ALLOWED_DIRS` environment variable constrains all operations to specified directories and their subdirectories. Paths are resolved to canonical absolute form before comparison, blocking traversal attacks.
- **Row limits** — Reads are capped at 10,000 rows; writes at 50,000 rows, preventing resource exhaustion.

## Custom Code Execution Sandbox [5][9][10]

The `execute_custom_code` tool permits AI-generated Python to transform DataFrames. Three layers secure it:

**Layer 1 — AST Static Analysis (pre-execution):**
All `import` statements, dunder attribute access, and a blocklist of dangerous names (`exec`, `eval`, `compile`, `open`, `__import__`, `globals`, `locals`, `getattr`, `setattr`, `delattr`, `vars`, `dir`, `breakpoint`) are rejected. Module attribute access is blocked for `os`, `sys`, `subprocess`, `shutil`, and `pathlib`. Approximately 40 pandas/numpy I/O methods are also blocked, preventing file system escape via data library APIs.

**Layer 2 — Restricted Execution Namespace:**
`__builtins__` is replaced with a curated whitelist of safe functions. The namespace contains only `df`, `pd`, `np`, and `result` — no file system, network, or process access is possible.

**Layer 3 — Expression Validator:**
Mathematical expressions (used in goal-seek and computed columns) permit only arithmetic, comparison, and boolean operators via an AST node whitelist. Only nine safe math functions are callable: `sqrt`, `log`, `log10`, `exp`, `sin`, `cos`, `tan`, `abs`, `pow`.

## Workbook Handling Safety

All file operations funnel through `validate_file_path` → `load_workbook_safe` / `save_workbook_safe`. Workbooks are opened in `try/finally` blocks ensuring closure on exceptions. `.xlsm` files automatically preserve VBA macros.

# Stateless Execution Model

No in-memory caches, singleton registries, or mutable module-level state exist. Every tool invocation independently opens, operates on, and closes the workbook. This ensures:

- **Thread safety** — No shared mutable state between concurrent invocations.
- **Crash resilience** — A failed invocation leaves no corrupted state for subsequent calls.
- **Predictability** — Tool behaviour depends solely on the file on disc and the provided parameters.

# Testing & Development

When the environment variable `MCP_SERVER_DISABLE_TOOL_REGISTRATION=1` is set, the server substitutes a no-op stub for FastMCP. This permits the entire codebase to be imported and tested without registering real tools or starting a transport — enabling unit and integration tests to exercise business logic in isolation.

# References

1. Model Context Protocol specification — https://modelcontextprotocol.io/
2. MCP Python SDK — https://github.com/modelcontextprotocol/python-sdk
3. python-calamine (Rust-based Excel reader) — https://pypi.org/project/python-calamine/
4. openpyxl documentation — https://openpyxl.readthedocs.io/
5. Python ast module documentation — https://docs.python.org/3/library/ast.html
6. Pydantic v2 documentation — https://docs.pydantic.dev/latest/
7. pandas read_excel with calamine engine — https://pandas.pydata.org/docs/reference/api/pandas.read_excel.html
8. FastMCP pattern in MCP SDK — https://github.com/modelcontextprotocol/python-sdk/blob/main/README.md
9. OWASP Code Injection — https://owasp.org/www-community/attacks/Code_Injection
10. Python restricted execution model — https://docs.python.org/3/library/functions.html#exec
