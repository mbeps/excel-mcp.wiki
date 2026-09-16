# 1. Workbook Management

Five tools for workbook lifecycle and sheet management.

## get_workbook_metadata (read-only)

Retrieves structural metadata about an existing workbook without modifying it.

**Parameters:**

| Name      | Type   | Required | Description                                 |
| --------- | ------ | -------- | ------------------------------------------- |
| file_path | string | yes      | Absolute or relative path to the .xlsx file |

**Algorithm:**
Opens the workbook in read-only mode via openpyxl. Iterates every sheet and collects its name, minimum row, maximum row, minimum column, and maximum column. Records the active sheet name and enumerates all defined named ranges (capturing both the name and its destination reference).

**Return structure — WorkbookMetadata:**

| Field        | Type           | Notes                                                                                    |
| ------------ | -------------- | ---------------------------------------------------------------------------------------- |
| file_path    | string         | Echo of the input path                                                                   |
| sheets       | list           | Each entry contains: name (string), min_row, max_row, min_col, max_col (all int or null) |
| active_sheet | string or null | Name of the currently active sheet                                                       |
| named_ranges | list           | Each entry contains: name (string), destination (string)                                 |

Row and column bounds are null for sheets that contain no data. This allows consumers to distinguish genuinely empty sheets from sheets whose content starts at row 1, column 1.

---

## create_workbook

Creates a new Excel workbook on disc with one or more named sheets.

**Parameters:**

| Name        | Type            | Required | Default | Description                              |
| ----------- | --------------- | -------- | ------- | ---------------------------------------- |
| file_path   | string          | yes      | —       | Path for the new workbook                |
| sheet_names | list of strings | no       | —       | Ordered list of sheet names to create    |
| sheet_name  | string          | no       | —       | Legacy parameter for a single sheet name |

**Algorithm:**
Instantiates a new openpyxl Workbook. If `sheet_names` is provided, each name is created as a worksheet in the listed order. The default sheet titled "Sheet" (which openpyxl always generates) is removed unless it appears in the requested names. If only `sheet_name` is supplied, it is promoted into a single-element `sheet_names` list. If both are present, `sheet_name` is silently ignored.

Parent directories in the file path are created automatically if they do not already exist.

**Return structure — WorkbookCreatedResult:**

| Field     | Type            |
| --------- | --------------- |
| file_path | string          |
| sheets    | list of strings |

---

## get_sheet_summary (read-only)

Returns a concise summary of a single worksheet's dimensions and header row.

**Parameters:**

| Name       | Type   | Required |
| ---------- | ------ | -------- |
| file_path  | string | yes      |
| sheet_name | string | yes      |

**Algorithm:**
Attempts to read the sheet using pandas with the calamine engine, which provides more accurate row and column counts than openpyxl's max_row/max_column properties (which can be inflated by formatting or stale metadata). Falls back to openpyxl if the pandas/calamine read fails for any reason.

Headers are extracted from the first row of the used region. The used range is expressed in A1 notation (e.g. "A1:G50").

**Return structure — SheetSummary:**

| Field      | Type            | Notes                               |
| ---------- | --------------- | ----------------------------------- |
| name       | string          | Sheet name                          |
| row_count  | int             | Total rows including the header row |
| col_count  | int             | Total columns                       |
| headers    | list of strings | Values from the first row           |
| used_range | string          | A1-notation range                   |

Empty sheets return row_count and col_count as zero, headers as an empty list, and used_range as an empty string.

---

## write_multi_sheet

Writes a complete multi-sheet workbook from structured data, always creating a new file.

**Parameters:**

| Name      | Type                    | Required | Description         |
| --------- | ----------------------- | -------- | ------------------- |
| file_path | string                  | yes      | Output path         |
| sheets    | list of SheetDefinition | yes      | One entry per sheet |

Each **SheetDefinition** contains:

| Field         | Type            | Required | Description                                          |
| ------------- | --------------- | -------- | ---------------------------------------------------- |
| name          | string          | yes      | Sheet name                                           |
| headers       | list of strings | no       | Header labels for row 1                              |
| data / values | list of lists   | no       | Data rows (2D array)                                 |
| column_widths | dict            | no       | Mapping of column letter to width in character units |

**Algorithm:**
Creates a brand-new workbook — any existing file at the path is overwritten. For each sheet definition: writes headers (if provided) in bold at row 1, then writes data starting at row 2 (or row 1 if no headers are provided). Applies column widths from the letter-to-width mapping when supplied.

**Return structure — WriteMultiSheetResult:**

| Field          | Type   |
| -------------- | ------ |
| file_path      | string |
| sheets_created | list   |

Each entry in sheets_created contains: name (string), header_count (int), row_count (int), column_widths_set (bool).

---

## sheet_management (dispatcher: action)

Performs structural operations on worksheets within a workbook. The `action` parameter selects the sub-operation.

**Actions:** rename, delete, copy, hide, unhide, tab_color, move

### rename

Renames an existing sheet.

- Requires `new_name` (string).
- Sets the worksheet's title property to the new name.
- Returns a confirmation string.

### delete

Deletes a sheet from the workbook.

- Raises an error if only one sheet remains — Excel workbooks must contain at least one visible sheet.
- Returns a confirmation string.

### copy

Duplicates a sheet within the same workbook.

- Requires `new_name` (string) for the copy.
- Uses openpyxl's `copy_worksheet` method, which faithfully copies cell values, styles, and merged cell regions. However, embedded objects such as charts, images, and data validations may not transfer correctly.
- Returns a confirmation string.

### hide

Hides a sheet from the Excel tab bar.

- Prevents hiding if it would leave zero visible sheets.
- Sets the sheet's state property to `"hidden"`.
- Returns a confirmation string.

### unhide

Makes a hidden sheet visible again.

- Sets the sheet's state property to `"visible"`.
- Returns a confirmation string.

### tab_color

Sets or clears the coloured tab indicator for a sheet.

- Requires `color` (string): a 6-character hexadecimal colour code (e.g. `FF0000` for red).
- The special value `"000000"` (black) clears the tab colour entirely.
- Strips a leading `#` character if present and validates that the remaining string is a valid 6-character hex value.
- Returns a confirmation string.

### move

Repositions a sheet within the workbook's tab order.

- Requires `offset` (signed integer): positive values move the sheet rightward, negative values move it leftward.
- Uses openpyxl's `move_sheet` method.
- Returns the new 0-based index and the updated sheet order.

---

# 2. Cell Operations

Six tools for reading, writing, and manipulating cell data.

## read_cells (dispatcher: mode)

Reads cell values from a worksheet. The `mode` parameter selects the read strategy.

**Modes:** single, range, chunked

### single

Reads the value of a single cell.

**Parameters:**

| Name             | Type   | Required | Default |
| ---------------- | ------ | -------- | ------- |
| cell_ref         | string | yes      | —       |
| include_formula  | bool   | no       | false   |
| include_metadata | bool   | no       | false   |

**Algorithm:**
Opens the workbook in read-only mode for performance, unless `include_metadata` is requested — merged cell detection requires the full (non-read-only) workbook mode.

**Return fields:**

| Field         | Type           | Notes                                                    |
| ------------- | -------------- | -------------------------------------------------------- |
| cell_ref      | string         | Echo of input                                            |
| value         | any            | The cell's current value                                 |
| data_type     | string         | openpyxl type code (e.g. "s" for string, "n" for number) |
| formula       | string or null | Present only when include_formula is true                |
| is_merged     | bool           | Present only when include_metadata is true               |
| has_comment   | bool           | Present only when include_metadata is true               |
| has_hyperlink | bool           | Present only when include_metadata is true               |
| number_format | string         | Present only when include_metadata is true               |

### range

Reads a rectangular block of cells.

**Parameters:**

| Name          | Type   | Required | Default |
| ------------- | ------ | -------- | ------- |
| start_cell    | string | yes      | —       |
| end_cell      | string | yes      | —       |
| show_formula  | bool   | no       | false   |
| show_style    | bool   | no       | false   |
| output_format | string | no       | "json"  |
| max_cells     | int    | no       | —       |

**Algorithm:**
When `max_cells` is provided, truncation is performed on a row basis: the tool calculates the maximum number of complete rows that fit within the cell budget. At least one row is always returned, even if that single row exceeds `max_cells`.

In JSON format, the return includes `rows` (a 2D list), `row_count`, `col_count`, and a `truncated` boolean (always present regardless of whether truncation occurred). In HTML format, `rows` is replaced with an HTML `<table>` string.

When `show_style` is true, each cell's value is replaced by an object that includes per-cell style information: font_name, font_size, bold, italic, font_color, fill_color, number_format, and alignment details (horizontal, vertical, wrap_text).

### chunked

Paginated streaming read for large sheets.

**Parameters:**

| Name       | Type | Required | Default |
| ---------- | ---- | -------- | ------- |
| start_row  | int  | no       | 0       |
| chunk_size | int  | no       | 1000    |

**Algorithm:**
Reads the entire sheet into a pandas DataFrame using the calamine engine (with openpyxl as fallback), then slices the requested chunk. This means memory consumption is proportional to the total sheet size, not the chunk size — an important consideration for very large workbooks.

`start_row` is 0-based (0 = first data row after headers).

**Return fields:**

| Field          | Type          | Notes                                                                      |
| -------------- | ------------- | -------------------------------------------------------------------------- |
| rows           | list of dicts | Each dict is keyed by column name                                          |
| chunk_start    | int           | 0-based start index of this chunk                                          |
| chunk_size     | int           | Actual number of rows returned (may be less than requested at end of data) |
| has_more       | bool          | Whether additional chunks remain                                           |
| next_start_row | int           | Value to pass as start_row for the next request                            |
| total_rows     | int           | Total rows in the sheet                                                    |
| current_page   | int           | 1-based page number                                                        |
| total_pages    | int           | Total number of pages                                                      |

---

## write_cells (dispatcher: mode)

Writes values to cells. The `mode` parameter selects the write strategy.

**Modes:** single, range, series, merge, unmerge

### single

Writes a single value to a single cell.

- Parameters: `cell_ref` (string), `value` (any).
- Returns a confirmation string.

### range

Writes a two-dimensional array of values starting at a specified cell.

- Parameters: `start_cell` (string), `data` or `values` (list of lists).
- Writes row by row, column by column from the start cell. No validation is performed to ensure all inner lists have equal length — ragged arrays are written as-is.
- Returns a confirmation string.

### series

Fills a sequence of values following a pattern.

**Parameters:**

| Name        | Type   | Required | Default | Description                                          |
| ----------- | ------ | -------- | ------- | ---------------------------------------------------- |
| start_cell  | string | yes      | —       | First cell of the series                             |
| count       | int    | yes      | —       | Number of cells to fill                              |
| series_type | string | yes      | —       | One of: "number", "date", "text_increment", "custom" |
| step        | varies | no       | —       | Increment value (meaning varies by type)             |
| direction   | string | no       | "down"  | "down" or "right"                                    |
| start_value | varies | no       | —       | Override the starting value                          |

**Series type behaviours:**

- **number**: generates an arithmetic progression. The starting value is taken from the cell's existing value or from `start_value` (defaulting to 0). `step` is the numeric increment (default 1). Values that are exactly equal to their integer conversion are written as integers rather than floats.
- **date**: uses pandas `date_range` to generate dates. `step` is a pandas frequency string (e.g. `"1D"` for daily, `"ME"` for month-end). Writes Python datetime objects.
- **text_increment**: extracts trailing digits from the start value using a regular expression (e.g. `"Item001"` → prefix `"Item"`, number `001`). Increments the numeric portion while preserving zero-padding width (e.g. `Item001`, `Item002`, `Item003`).
- **custom**: repeats the `step` value for `count` cells. Useful for filling a range with a constant.

**Return fields:** start_cell, end_cell, count, values_written.

### merge

Merges a range of cells into a single merged region.

- Parameters: `start_cell`, `end_cell`.
- Returns a success dictionary.

### unmerge

Removes a merged cell region.

- Parameters: `start_cell`, `end_cell`.
- Returns a success dictionary.

---

## clear_range

Clears all cell values within a rectangular range without affecting formatting.

**Parameters:**

| Name       | Type   | Required |
| ---------- | ------ | -------- |
| file_path  | string | yes      |
| sheet_name | string | yes      |
| start_cell | string | yes      |
| end_cell   | string | yes      |

**Algorithm:**
Sets every cell's value within the range to null. Styles, number formats, and merged cell regions are preserved. This tool is annotated as destructive in its registration metadata.

---

## copy_range

Copies a range of cells from one location to another, optionally across sheets.

**Parameters:**

| Name              | Type   | Required | Default |
| ----------------- | ------ | -------- | ------- |
| source_sheet      | string | yes      | —       |
| source_range      | string | yes      | —       |
| dest_sheet        | string | yes      | —       |
| dest_range        | string | yes      | —       |
| copy_values       | bool   | no       | true    |
| copy_styles       | bool   | no       | true    |
| paste_values_only | bool   | no       | false   |

**Algorithm:**
When `paste_values_only` is true, the workbook is opened a second time in `data_only` mode to read computed values instead of formula strings. This replaces any formulas with their last-cached results (the values Excel computed on its most recent save).

When `copy_styles` is true, the tool deep-copies the font, fill, border, alignment, and number_format from each source cell to the corresponding destination cell.

---

## find_replace

Performs a find-and-replace operation across cells in a sheet.

**Parameters:**

| Name         | Type   | Required | Default |
| ------------ | ------ | -------- | ------- |
| file_path    | string | yes      | —       |
| sheet_name   | string | yes      | —       |
| find_text    | string | yes      | —       |
| replace_text | string | yes      | —       |
| match_case   | bool   | no       | false   |
| cell_range   | string | no       | —       |

**Algorithm:**
Iterates through cells (constrained to `cell_range` if provided, otherwise the entire used region). Only modifies cells whose openpyxl data type is string. For case-insensitive matching, performs a lowercase comparison but preserves the case of the non-matched portions of the string.

**Return fields:** replacements_made (int).

---

## transpose_range

Transposes a block of data, swapping rows and columns.

**Parameters:**

| Name         | Type   | Required |
| ------------ | ------ | -------- |
| file_path    | string | yes      |
| sheet_name   | string | yes      |
| source_range | string | yes      |
| target_cell  | string | yes      |

**Algorithm:**
Reads the entire source range into a two-dimensional list, transposes it (row indices become column indices and vice versa), then writes the transposed data starting at the target cell. Returns a confirmation string.

---

# 3. Formatting

Five tools for visual styling of cells and ranges.

## format_cells

Applies comprehensive visual formatting to a range of cells.

**Parameters:**

| Name                | Type   | Required | Default | Description                              |
| ------------------- | ------ | -------- | ------- | ---------------------------------------- |
| file_path           | string | yes      | —       | Workbook path                            |
| sheet_name          | string | yes      | —       | Target sheet                             |
| cell_range          | string | yes      | —       | A1-notation range                        |
| bold                | bool   | no       | false   | Bold font weight                         |
| italic              | bool   | no       | false   | Italic style                             |
| font_size           | int    | no       | —       | Font size in points                      |
| font_color          | string | no       | —       | 6-char hex colour                        |
| font_name           | string | no       | —       | Font family name                         |
| underline           | string | no       | —       | Underline style                          |
| strikethrough       | bool   | no       | false   | Strikethrough                            |
| bg_color            | string | no       | —       | Background fill (solid only), 6-char hex |
| horizontal          | string | no       | —       | Horizontal alignment                     |
| vertical            | string | no       | —       | Vertical alignment                       |
| wrap_text           | bool   | no       | —       | Text wrapping                            |
| text_rotation       | int    | no       | —       | Rotation in degrees                      |
| indent              | int    | no       | —       | Indentation level                        |
| shrink_to_fit       | bool   | no       | —       | Shrink text to fit cell                  |
| border_style        | string | no       | —       | Uniform border style for all four sides  |
| border_color        | string | no       | —       | Uniform border colour                    |
| top_border_style    | string | no       | —       | Per-side override                        |
| bottom_border_style | string | no       | —       | Per-side override                        |
| left_border_style   | string | no       | —       | Per-side override                        |
| right_border_style  | string | no       | —       | Per-side override                        |
| number_format       | string | no       | —       | Raw Excel format code or named preset    |
| preserve_existing   | bool   | no       | false   | Merge with existing styles               |

**Horizontal alignment values:** left, center, right, fill, justify, centerContinuous, distributed.

**Vertical alignment values:** top, center, bottom, justify, distributed.

**Border styles (13 supported):** dashDot, dashDotDot, dashed, dotted, double, hair, medium, mediumDashDot, mediumDashDotDot, mediumDashed, slantDashDot, thick, thin.

**Number format presets (20):** integer, decimal1, decimal2, decimal3, percentage, percentage0, currency, currency0, accounting, date, date_us, date_eu, datetime, time, time_short, scientific, fraction, thousands, thousands2, text.

**Algorithm:**
Constructs openpyxl Font, PatternFill, Alignment, and Border objects from the provided parameters and applies them to every cell in the range.

When `preserve_existing` is true, the tool reads each cell's existing style objects first and merges the new attributes on top — only explicitly provided attributes overwrite existing values. **Important caveat:** boolean options such as `bold` default to `false` at the parameter level, making it impossible for the tool to distinguish "user explicitly set bold to false" from "user did not provide bold at all". Consequently, preserve mode cannot reliably preserve existing boolean formatting attributes unless the caller omits them entirely from the request.

---

## auto_fit_columns

Adjusts all column widths to fit their content.

**Parameters:**

| Name       | Type   | Required |
| ---------- | ------ | -------- |
| file_path  | string | yes      |
| sheet_name | string | yes      |

**Algorithm:**
Iterates every column in the used range, calculates the maximum character length across all cells in that column, and sets the column width to that length plus a padding of 2 characters.

This is a purely character-count-based heuristic. It does not account for font metrics (proportional fonts, different sizes), merged cells, or line breaks within cells. For most standard worksheets the results are acceptable, but columns with wide characters or mixed fonts may need manual adjustment.

---

## copy_cell_format

Copies visual formatting from a single source cell to every cell in a target range.

**Parameters:**

| Name         | Type   | Required |
| ------------ | ------ | -------- |
| file_path    | string | yes      |
| sheet_name   | string | yes      |
| source_cell  | string | yes      |
| target_range | string | yes      |

**Algorithm:**
Deep-copies the font, fill, border, alignment, and number_format from the source cell to each cell in the target range. Both the source cell reference and target range are validated for Excel range format correctness before processing.

**Return fields:** cells_formatted (int).

---

## clear_cell_format

Strips all formatting from cells in a range, returning them to default appearance.

**Parameters:**

| Name       | Type   | Required |
| ---------- | ------ | -------- |
| file_path  | string | yes      |
| sheet_name | string | yes      |
| range_str  | string | yes      |

**Algorithm:**
Resets font, fill, border, and alignment to openpyxl defaults, and sets number_format to `"General"`. Cell values are left untouched.

**Return fields:** cells_cleared (int).

---

## apply_named_style

Applies one of Excel's built-in named styles to a range of cells.

**Parameters:**

| Name       | Type   | Required |
| ---------- | ------ | -------- |
| file_path  | string | yes      |
| sheet_name | string | yes      |
| range_str  | string | yes      |
| style_name | string | yes      |

**Algorithm:**
Performs a case-insensitive lookup against the 47 built-in Excel named styles. Supported styles include: Good, Bad, Neutral, Normal, Input, Output, Title, Heading 1 through Heading 4, Accent1 through Accent6, the 20%/40%/60% variants of each accent, Warning Text, Explanatory Text, Note, and several others. If the style name is not recognised, an error is raised.

**Return fields:** cells_styled (int).

---

# 4. Formulas

Two dispatcher tools for formula management and auditing.

## formula_write (dispatcher: action)

Writes and manipulates formulas. The `action` parameter selects the sub-operation.

**Actions:** set, batch, fill, auto_sum

### set

Writes a single formula to a cell.

**Parameters:**

| Name         | Type   | Required | Default |
| ------------ | ------ | -------- | ------- |
| cell_ref     | string | yes      | —       |
| formula      | string | yes      | —       |
| is_array     | bool   | no       | false   |
| target_range | string | no       | —       |

**Algorithm:**
Automatically strips curly braces from the formula string (Excel's visual array formula notation) and prepends `"="` if the formula does not already start with one.

For array formulas (`is_array` = true), constructs an openpyxl ArrayFormula object referencing `target_range` as the spill area. If `target_range` is not provided, the array formula's range defaults to the single cell at `cell_ref`.

### batch

Writes multiple formulas in a single operation.

**Parameters:**

| Name     | Type | Required |
| -------- | ---- | -------- |
| formulas | dict | yes      |

The dict maps cell references (strings) to formula strings. Each formula is auto-prepended with `"="` if missing. The workbook is saved once after all formulas have been set, making this more efficient than repeated `set` calls.

Array formula support is not available in batch mode.

### fill

Copies a formula from a source cell across a range, adjusting relative references.

**Parameters:**

| Name         | Type   | Required |
| ------------ | ------ | -------- |
| cell_ref     | string | yes      |
| target_range | string | yes      |

**Algorithm:**
Reads the formula from the source cell, then uses openpyxl's Translator class to adjust relative references for each cell in the target range. This replicates Excel's drag-fill behaviour: references locked with `$` (absolute references) remain fixed, while unlocked references shift according to each target cell's offset from the source.

**Return fields:** cells_filled (int), source_formula (string).

### auto_sum

Inserts a SUM formula with automatic range detection.

**Parameters:**

| Name         | Type   | Required |
| ------------ | ------ | -------- |
| cell_ref     | string | yes      |
| source_range | string | no       |

**Algorithm:**
If `source_range` is provided, writes `=SUM(source_range)` directly to the target cell. Otherwise, applies a heuristic: scans upward from the target cell looking for consecutive cells containing numeric values. If no numerics are found upward, scans leftward instead. If neither direction yields numeric cells, raises an error.

**Return fields:** formula (string), cell (string).

---

## formula_audit (dispatcher: action, read-only)

Inspects and audits formulas without modifying the workbook.

**Actions:** value, errors, precedents, dependents, list

### value

Reads the cached computed result of a formula cell.

**Algorithm:**
Opens the workbook with `data_only` mode enabled, which causes openpyxl to return cached values rather than formula strings. If the cached value is null, re-opens the workbook without `data_only` to check whether a formula actually exists in the cell. If a formula is present but its value is null, returns a warning explaining that the file must be opened and saved by Excel to populate the cached computation results.

### errors

Finds cells containing formula errors across a sheet or range.

**Parameters:** optional range to constrain the scan.

**Algorithm:**
Scans cell values (as strings) for known Excel error indicators: `#REF!`, `#VALUE!`, `#DIV/0!`, `#N/A`, `#NAME?`, `#NUM!`, `#NULL!`, `#SPILL!`.

**Return fields:** errors (list of objects, each with cell reference and error string), count (int).

### precedents

Identifies the cells that feed into a given formula.

**Algorithm:**
Uses regular expression matching to extract A1-style cell references from the formula string. Handles optional sheet name prefixes (e.g. `Sheet2!A1`) and absolute reference markers (`$`). When a range reference is encountered (e.g. `A1:A10`), it is expanded into individual cell coordinates.

**Limitation:** This is a regex-based approach. It cannot resolve references constructed dynamically via `INDIRECT()`, structured table references, or dynamic array spill ranges.

### dependents

Finds all cells that reference a given cell.

**Algorithm:**
Scans every formula cell in the sheet. For each formula, checks whether it contains a direct reference to the target cell (using word-boundary regex matching) or whether the target cell falls within any range referenced by that formula (using coordinate containment checks).

**Limitations:** Scans only the current sheet — cross-sheet dependents are not detected. Performance may degrade on large worksheets with many formula cells.

### list

Enumerates every formula cell in the sheet.

**Return:** A list of (cell_ref, formula) pairs for every cell whose value begins with `"="`.

---

# 5. Charts

One dispatcher tool with 10 actions for the full chart lifecycle and configuration.

## chart (dispatcher: action)

**Actions:** create, delete, list, add_series, set_axes, trendline, combo, data_labels, legend, update

### create

Creates a new chart and anchors it to the worksheet.

**Parameters:**

| Name             | Type   | Required | Default  |
| ---------------- | ------ | -------- | -------- |
| data_range       | string | yes      | —        |
| chart_type       | string | no       | "column" |
| target_cell      | string | no       | "E1"     |
| title            | string | no       | —        |
| x_axis_title     | string | no       | —        |
| y_axis_title     | string | no       | —        |
| style            | int    | no       | 10       |
| width            | float  | no       | 15       |
| height           | float  | no       | 10       |
| categories_range | string | no       | —        |

**Supported chart types:** bar (horizontal bars), column (vertical bars), line, pie, scatter, area, radar, doughnut, bubble, stock.

**Data reference construction varies by chart type:**

- **Standard types** (bar, column, line, pie, area, radar, doughnut): the first column of the data range is treated as category labels; remaining columns become individual data series. If `categories_range` is explicitly provided, the entire data range is treated as data and the separate range supplies categories.
- **Scatter**: the first column supplies x-axis values; remaining columns become y-series plotted against those x-values. `categories_range` overrides the x-values source.
- **Bubble**: columns 1, 2, and 3 of the data range are interpreted as x-values, y-values, and bubble sizes respectively. `categories_range` is ignored.
- **Stock**: the first column supplies category labels (typically dates); remaining columns are expected to contain OHLC (Open, High, Low, Close) data. `categories_range` overrides the category source.

The header row is always assumed to be present (`titles_from_data` is set to true). Axis title assignment is skipped for pie and doughnut chart types (which have no axes). Any sheet name prefix (e.g. `"Sheet1!"`) is stripped from range strings automatically.

### delete

Removes a chart from the worksheet.

**Parameters:**

| Name        | Type   | Required |
| ----------- | ------ | -------- |
| chart_title | string | no       |
| chart_index | int    | no       |

`chart_title` takes precedence over `chart_index` when both are provided. `chart_index` is 0-based. Title extraction handles openpyxl's internal Title and Text wrapper objects, rich text paragraph structures, and string references.

### list

Returns a summary of all charts on the sheet.

**Return:** A list of objects, each containing:
- **title**: the chart title (string or null)
- **type**: the openpyxl class name (e.g. `"BarChart"`, `"LineChart"`)
- **position**: the anchor cell as an A1 reference, or `"unknown"` if the anchor type is not resolvable

### add_series

Adds a new data series to an existing chart.

**Parameters:** `chart_index` (0-based), plus series data range and optional title. The series is appended to the chart's existing series collection.

### set_axes

Configures axis properties on an existing chart.

**Parameters:**

| Name            | Type   | Description                        |
| --------------- | ------ | ---------------------------------- |
| chart_index     | int    | 0-based chart index                |
| x_axis_title    | string | Title for the category axis        |
| y_axis_title    | string | Title for the value axis           |
| min_val         | float  | Minimum scale bound                |
| max_val         | float  | Maximum scale bound                |
| number_format   | string | Axis label number format           |
| log_scale       | bool   | Enable logarithmic scale (base 10) |
| category_labels | string | Range for category labels          |

Rejects the operation for pie and doughnut chart types, which do not have configurable axes.

### trendline

Adds a trendline to a specific data series within a chart.

**Parameters:**

| Name           | Type   | Description                                                                 |
| -------------- | ------ | --------------------------------------------------------------------------- |
| chart_index    | int    | 0-based chart index                                                         |
| series_index   | int    | 0-based series index within the chart                                       |
| trendline_type | string | One of: linear, exponential, polynomial, logarithmic, moving_average, power |
| forward        | float  | Number of periods to forecast forward                                       |
| backward       | float  | Number of periods to forecast backward                                      |

### combo

Creates a combination bar-and-line chart from a single data range.

**Parameters:**

| Name          | Type        | Description                                                    |
| ------------- | ----------- | -------------------------------------------------------------- |
| data_range    | string      | The data range                                                 |
| bar_columns   | list of int | 1-based column indices (relative to data range) for bar series |
| line_columns  | list of int | 1-based column indices for line series                         |
| x_axis_column | int         | 0-based column index for x-axis categories                     |
| title         | string      | Chart title                                                    |
| target_cell   | string      | Anchor cell                                                    |

**Algorithm:**
Creates a BarChart for the bar columns and a LineChart for the line columns. Combines them using openpyxl's `+=` operator, which overlays the line chart onto the bar chart's plot area. The result is a single chart object with two distinct visualisation types sharing a common category axis.

### data_labels

Configures data label display on a chart.

**Parameters:**

| Name             | Type   | Description                                  |
| ---------------- | ------ | -------------------------------------------- |
| chart_title      | string | Identifies the chart by title                |
| show_value       | bool   | Display the data value                       |
| show_category    | bool   | Display the category name                    |
| show_series_name | bool   | Display the series name                      |
| show_percentage  | bool   | Display percentage (useful for pie/doughnut) |
| position         | string | Label position code                          |

**Position codes:** b (bottom), t (top), l (left), r (right), ctr (centre), inBase, inEnd, outEnd.

The chart is located by matching its title against all charts on the sheet.

### legend

Controls legend visibility and placement.

**Parameters:**

| Name        | Type   | Description                   |
| ----------- | ------ | ----------------------------- |
| chart_title | string | Identifies the chart by title |
| show_legend | bool   | Show or hide the legend       |
| position    | string | Legend position code          |

**Position codes:** b (bottom), t (top), l (left), r (right), tr (top-right).

### update

Modifies properties of an existing chart.

**Parameters:**

| Name        | Type   | Description                               |
| ----------- | ------ | ----------------------------------------- |
| chart_index | int    | 0-based chart index                       |
| title       | string | New title (empty string clears the title) |
| width       | float  | New width                                 |
| height      | float  | New height                                |
| target_cell | string | New anchor cell position                  |

---

# 6. Worksheet Operations

Four dispatcher tools for view settings, structural modifications, print configuration, and cross-sheet data transfers.

## worksheet_view (dispatcher: action)

Controls worksheet display settings.

**Actions:** freeze, auto_filter, set_gridlines

### freeze

Freezes panes at a specified cell reference.

- The cell reference indicates the first unfrozen cell — rows above and columns to the left of this cell are frozen.
- Passing `"A1"` or null removes all pane freezes (unfreezes the sheet).

### auto_filter

Sets or removes auto-filter dropdown arrows on a range.

- When a range is provided, auto-filter dropdowns appear on the header row of that range.
- When the range is cleared, the auto-filter is removed.

### set_gridlines

Shows or hides the worksheet gridlines.

- Accepts a boolean parameter controlling gridline visibility.

---

## worksheet_structure (dispatcher: action, annotated destructive)

Modifies the structural layout of a worksheet. All actions in this tool are annotated as destructive operations.

**Actions:** insert_rows, delete_rows, insert_cols, delete_cols, set_row_height, set_col_width, group_rows, group_cols, ungroup_rows, ungroup_cols

### insert_rows

Inserts one or more blank rows at a specified position.

- Parameters: `row` (1-based position), `count` (default 1).
- Uses openpyxl's native `insert_rows` method, which shifts all existing content below the insertion point downward.

### delete_rows

Deletes one or more rows at a specified position.

- Parameters: `row` (1-based position), `count` (default 1).
- Uses openpyxl's native `delete_rows`, shifting remaining content upward.

### insert_cols

Inserts one or more blank columns at a specified position.

- Parameters: `col` (1-based position), `count` (default 1).
- Shifts existing content rightward.

### delete_cols

Deletes one or more columns at a specified position.

- Parameters: `col` (1-based position), `count` (default 1).
- Shifts remaining content leftward.

### set_row_height

Sets the height of one or more rows.

- Parameters: `rows` (list of 1-based row numbers), `height` (in points).
- Applies the same height to every listed row.

### set_col_width

Sets the width of one or more columns.

- Parameters: `columns` (list of column letters), `width` (in character units — the standard Excel width measure).
- Applies the same width to every listed column.

### group_rows

Groups a range of rows under an outline level for collapsible hierarchy.

- Parameters: `start_row`, `end_row` (1-based), `outline_level` (default 1), `hidden` (bool).
- When `hidden` is true, sets the collapsed flag on the summary row (end_row + 1) to ensure correct expand/collapse behaviour when opened in Excel.

### group_cols

Groups a range of columns under an outline level.

- Parameters: `start_col`, `end_col` (1-based integers — internally converted to column letters), `outline_level` (default 1), `hidden` (bool).
- Collapse behaviour mirrors group_rows.

### ungroup_rows

Removes row grouping.

- Parameters: `start_row`, `end_row` (1-based).
- Resets the outline level to 0 and unhides the rows.

### ungroup_cols

Removes column grouping.

- Parameters: `start_col`, `end_col` (1-based integers).
- Resets the outline level to 0 and unhides the columns.

---

## worksheet_print (dispatcher: action)

Configures print and page layout settings.

**Actions:** set_print_area, set_page_setup, set_print_titles, add_page_break, remove_page_break

### set_print_area

Defines the range of cells to include when the sheet is printed.

- Parameters: `print_area` (A1-notation range string).
- Sets the sheet's print area property directly.

### set_page_setup

Configures page orientation, paper size, and scaling.

**Parameters:**

| Name          | Type   | Description                          |
| ------------- | ------ | ------------------------------------ |
| orientation   | string | "portrait" or "landscape"            |
| paper_size    | int    | Paper size code (1 = Letter, 9 = A4) |
| fit_to_width  | int    | Number of pages wide                 |
| fit_to_height | int    | Number of pages tall                 |

When either `fit_to_width` or `fit_to_height` is provided, the sheet's `fitToPage` property is automatically enabled to activate Excel's fit-to-page scaling mode.

### set_print_titles

Sets rows and/or columns to repeat on every printed page.

**Parameters:**

| Name    | Type   | Description                        |
| ------- | ------ | ---------------------------------- |
| rows    | string | Row range to repeat, e.g. "1:2"    |
| columns | string | Column range to repeat, e.g. "A:B" |

Both values are validated against a regular expression to ensure correct format before being applied.

### add_page_break

Inserts manual page breaks.

**Parameters:**

| Name   | Type | Description                                     |
| ------ | ---- | ----------------------------------------------- |
| row    | int  | Insert a horizontal page break before this row  |
| column | int  | Insert a vertical page break before this column |

Both `row` and `column` must be >= 2 (a page break before row 1 or column 1 is meaningless). Either or both may be provided in a single call.

### remove_page_break

Removes existing page breaks.

**Parameters:**

| Name   | Type | Description                               |
| ------ | ---- | ----------------------------------------- |
| row    | int  | Row number of horizontal break to remove  |
| column | int  | Column number of vertical break to remove |

Matches breaks by their row or column identifier and removes them from the break collection.

---

## worksheet_transfer (dispatcher: action)

Moves and consolidates data across sheets and workbooks.

**Actions:** copy_range_across, copy_sheet_across, merge_workbooks, stack_sheets

### copy_range_across

Copies a range of cells from one sheet to another within the same workbook.

- Parameters: source sheet, source range, destination sheet, destination start cell.
- Optionally copies values, styles, or both (controlled by boolean flags).

### copy_sheet_across

Copies an entire sheet from one workbook to a different workbook.

**Algorithm:**
Reads all cell values, styles, and column widths from the source sheet and writes them to a new sheet in the destination workbook. If the destination workbook does not exist, it is created automatically.

The copy is cell-by-cell — it transfers values, font, fill, border, alignment, and number_format. Charts, images, data validations, and other embedded objects are not transferred.

### merge_workbooks

Combines multiple source workbooks into a single destination workbook.

**Parameters:** list of source file paths, destination file path, conflict_strategy.

**Conflict strategy** controls how duplicate sheet names are handled:
- **"rename"**: appends a numeric suffix (_2, _3, etc.) to duplicate sheet names.
- **"overwrite"**: replaces the existing sheet with the incoming one.

Each source sheet's values, styles, and column widths are copied to the destination. The destination workbook is created if it does not exist.

### stack_sheets

Vertically concatenates data from multiple sheets into a single destination sheet.

**Algorithm:**
Reads data from each specified source sheet and appends it row by row into the destination sheet, stacking them vertically. Headers from subsequent sheets can optionally be excluded to avoid repetition.

---

# 7. Data Analysis

Nine standalone tools for data inspection, filtering, sorting, and profiling.

## sort_data

Sorts sheet data in place by one or more columns.

**Parameters:**

| Name       | Type            | Required | Default | Description                                                                             |
| ---------- | --------------- | -------- | ------- | --------------------------------------------------------------------------------------- |
| file_path  | string          | yes      | —       | Path to the workbook                                                                    |
| sheet_name | string          | yes      | —       | Target sheet                                                                            |
| sort_by    | list of objects | no       | —       | Multi-column sort descriptors, each containing `column` (string) and `ascending` (bool) |
| column     | string          | no       | —       | Single column name for simple sorts                                                     |
| ascending  | bool            | no       | true    | Sort direction when using `column`                                                      |
| has_header | bool            | no       | true    | Whether the first row contains headers                                                  |

**Algorithm:**
Multi-column sort via `sort_by` takes precedence over the single-column `column` parameter. Raises an error if neither is provided. Reads the sheet into a pandas DataFrame, sorts via `sort_values`, then writes the sorted data back to the workbook cell by cell, clearing existing data rows first.

**Destructive:** overwrites sheet data in place.

---

## column_statistics (read-only)

Computes descriptive statistics for a single column.

**Parameters:**

| Name       | Type   | Required | Default | Description                                       |
| ---------- | ------ | -------- | ------- | ------------------------------------------------- |
| file_path  | string | yes      | —       | Path to the workbook                              |
| sheet_name | string | yes      | —       | Target sheet                                      |
| column     | string | yes      | —       | Column header name or Excel column letter (A–ZZZ) |
| has_header | bool   | no       | true    | Whether the first row contains headers            |

**Algorithm:**
Resolves the column by header name or by converting an Excel column letter (supporting A through ZZZ) to a zero-based index. For non-numeric columns, returns only the column name, count, and an informational message indicating that statistical measures are not applicable. For numeric columns, computes count, mean, median, minimum, maximum, standard deviation, and sum. When three or more non-null values are present, also computes skewness and kurtosis using scipy.stats with sample estimates (bias disabled).

**Return structure — ColumnStats (Pydantic model):**
Contains the column name, count, and — for numeric data — mean, median, min, max, std, sum, skewness, and kurtosis.

---

## aggregate_data (read-only)

Groups data by one or more columns and applies an aggregation function.

**Parameters:**

| Name         | Type           | Required | Default | Description                            |
| ------------ | -------------- | -------- | ------- | -------------------------------------- |
| file_path    | string         | yes      | —       | Path to the workbook                   |
| sheet_name   | string         | yes      | —       | Target sheet                           |
| group_by     | string or list | yes      | —       | Column(s) to group by                  |
| value_column | string         | yes      | —       | Column to aggregate                    |
| operation    | string         | no       | "sum"   | Aggregation operation                  |
| has_header   | bool           | no       | true    | Whether the first row contains headers |
| aggfunc      | dict           | no       | —       | Optional per-column function overrides |

**Algorithm:**
Supported operations are sum, mean, count, min, max, median, and std. When `aggfunc` is a dict, performs multi-column aggregation with per-column functions. Multi-level column names resulting from such aggregation are flattened with an underscore separator.

**Return structure:**
Contains the groups list (aggregated results), group_by columns, and operation name.

---

## find_duplicates (read-only)

Identifies all duplicate rows in a dataset.

**Parameters:**

| Name       | Type            | Required | Default | Description                            |
| ---------- | --------------- | -------- | ------- | -------------------------------------- |
| file_path  | string          | yes      | —       | Path to the workbook                   |
| sheet_name | string          | yes      | —       | Target sheet                           |
| columns    | list of strings | yes      | —       | Columns to check for duplicates        |
| has_header | bool            | no       | true    | Whether the first row contains headers |

**Algorithm:**
Uses pandas `duplicated` with `keep=False`, which marks ALL occurrences of duplicate rows — not just subsequent ones. This means the first occurrence of a duplicated row is also included in the results.

**Return structure:**
Contains duplicates (list of row lists), count of duplicate rows, and headers.

---

## vlookup_helper (read-only, optionally writes output)

Performs cross-workbook lookups with optional fuzzy matching.

**Parameters:**

| Name                | Type   | Required | Default | Description                                         |
| ------------------- | ------ | -------- | ------- | --------------------------------------------------- |
| lookup_file         | string | yes      | —       | Workbook containing lookup values                   |
| data_file           | string | yes      | —       | Workbook containing the data to search              |
| lookup_column       | string | yes      | —       | Column in the lookup file containing values to find |
| data_key_column     | string | yes      | —       | Column in the data file to match against            |
| data_return_columns | list   | yes      | —       | Columns to return from matching data rows           |
| lookup_sheet        | string | no       | —       | Sheet in the lookup file                            |
| data_sheet          | string | no       | —       | Sheet in the data file                              |
| fuzzy               | bool   | no       | false   | Enable fuzzy matching                               |
| fuzzy_threshold     | float  | no       | 0.8     | Minimum similarity score for fuzzy matches          |
| output_file         | string | no       | —       | File to write results to                            |
| header_row          | int    | no       | —       | Header row number                                   |

**Algorithm:**
Opens both workbooks independently in read-only mode. For exact matching, performs a linear scan of the data file and returns the first match per lookup value. For fuzzy matching, uses `difflib.SequenceMatcher` on lowercased strings to find the best match above the threshold, including a similarity score rounded to four decimal places. Unmatched lookups return null values. When an output file is provided, writes all results including similarity scores.

**Return structure:**
Contains matched count, unmatched count, total lookups, and a results list. Each result entry includes lookup_value, matched_value, similarity (if fuzzy), and a return_values dict.

---

## filter_data_advanced

Filters data using compound conditions with AND/OR logic.

**Parameters:**

| Name         | Type            | Required | Default | Description                                               |
| ------------ | --------------- | -------- | ------- | --------------------------------------------------------- |
| file_path    | string          | yes      | —       | Path to the workbook                                      |
| sheet_name   | string          | yes      | —       | Target sheet                                              |
| conditions   | list of objects | yes      | —       | Each condition contains `column`, `operator`, and `value` |
| logic        | string          | no       | "AND"   | Combination logic: "AND" or "OR"                          |
| output_sheet | string          | no       | —       | Sheet to write all matched rows to                        |
| header_row   | int             | no       | —       | Header row number                                         |

**Supported operators:** `==`, `!=`, `>`, `<`, `>=`, `<=`, `contains`, `startswith`, `endswith`. The `contains` operator is case-insensitive; `startswith` and `endswith` are case-sensitive.

**Algorithm:**
Builds a boolean mask per condition, then combines all masks sequentially using bitwise AND or OR depending on the logic parameter. The response data is truncated to the first 100 rows. If an output sheet is provided, ALL matched rows are written without truncation.

**Return structure:**
Contains rows (the true match count before truncation) and data (the truncated list of matched rows).

---

## insert_subtotals

Inserts SUBTOTAL formulas grouped by a column.

**Parameters:**

| Name                | Type   | Required | Default | Description                         |
| ------------------- | ------ | -------- | ------- | ----------------------------------- |
| file_path           | string | yes      | —       | Path to the workbook                |
| sheet_name          | string | yes      | —       | Target sheet                        |
| group_col           | string | yes      | —       | Column to group by                  |
| value_col           | string | yes      | —       | Column to subtotal                  |
| subtotal_func       | int    | no       | 9 (SUM) | SUBTOTAL function code              |
| include_grand_total | bool   | no       | true    | Whether to append a grand total row |

**Valid function codes:** 1 (AVERAGE), 2 (COUNT), 3 (COUNTA), 4 (MAX), 5 (MIN), 9 (SUM).

**Algorithm:**
Sorts data by the group column, then rewrites the entire sheet. Data rows are written first, followed by subtotal rows containing `=SUBTOTAL(func, range)` formulas inserted after each group. When enabled, a grand total row spans all data and subtotal rows.

**Destructive:** rewrites entire sheet structure.

---

## profile_data (read-only)

Produces a comprehensive statistical profile for every column in a dataset.

**Parameters:**

| Name       | Type   | Required | Default  | Description                                      |
| ---------- | ------ | -------- | -------- | ------------------------------------------------ |
| file_path  | string | yes      | —        | Path to the workbook                             |
| sheet      | string | no       | "Sheet1" | Target sheet                                     |
| data_range | string | no       | —        | Optional A1-notation range to restrict profiling |

**Algorithm:**
For each column, determines the data type, count, null count, unique count, and up to three sample values. Numeric columns additionally receive min, max, mean, median, standard deviation, and percentiles (25th, 75th, 90th) along with the interquartile range. Non-numeric columns additionally receive min and max string lengths plus the three most common values with their counts.

**Return structure:**
Contains row_count, column_count, and a columns list with a per-column profile object.

---

## value_counts (read-only)

Returns frequency counts or normalised proportions for a column.

**Parameters:**

| Name       | Type   | Required | Default | Description                            |
| ---------- | ------ | -------- | ------- | -------------------------------------- |
| file_path  | string | yes      | —       | Path to the workbook                   |
| sheet_name | string | yes      | —       | Target sheet                           |
| column     | string | yes      | —       | Column to count                        |
| normalize  | bool   | no       | false   | Return proportions instead of counts   |
| top_n      | int    | no       | —       | Limit to top N values                  |
| dropna     | bool   | no       | true    | Exclude null values                    |
| has_header | bool   | no       | true    | Whether the first row contains headers |

**Algorithm:**
Computes value frequencies for the specified column. When normalise is enabled, returns proportions instead of raw counts. Truncation only occurs via an explicit `top_n` parameter.

**Return structure:**
Contains column name, total_rows, the normalize flag, and a counts list of value/count pairs.

---

# 8. Pivot & ETL

Six standalone tools for pivoting, unpivoting, merging, and transforming datasets.

## create_pivot_table

Creates a pivot table from sheet data with optional date-based grouping.

**Parameters:**

| Name         | Type           | Required | Default | Description                                    |
| ------------ | -------------- | -------- | ------- | ---------------------------------------------- |
| file_path    | string         | yes      | —       | Path to the workbook                           |
| sheet_name   | string         | yes      | —       | Source sheet                                   |
| index_cols   | list           | yes      | —       | Row index columns                              |
| value_cols   | list           | yes      | —       | Value columns to aggregate                     |
| aggfunc      | string or dict | no       | "sum"   | Aggregation function(s)                        |
| output_sheet | string         | no       | —       | Sheet to write pivot results to                |
| output_file  | string         | no       | —       | File to write pivot results to                 |
| column_field | string         | no       | —       | Column for cross-tabulation                    |
| date_freq    | string         | no       | —       | Date grouping frequency (e.g. "ME", "YE", "W") |

**Algorithm:**
When `date_freq` is set, attempts to convert index columns to datetime and replaces them with pandas Grouper objects for period-based aggregation. Any aggregation function accepted by pandas `pivot_table` works, including sum, mean, count, min, max, median, std, var, first, last, nunique, and size. Multi-level column headers produced by `column_field` cross-tabulation are flattened with an underscore separator.

When `output_sheet` is provided, the tool persists the pivot definition to a hidden sheet named "_mcp_pivots" as a JSON blob in cell A1, enabling later refresh via the `refresh_pivot_table` tool.

**Return structure:**
Contains data (list of dicts), index_columns, value_columns, column_field, and operation.

---

## refresh_pivot_table

Regenerates a previously created pivot table from its stored definition.

**Parameters:**

| Name             | Type   | Required | Default | Description                               |
| ---------------- | ------ | -------- | ------- | ----------------------------------------- |
| file_path        | string | yes      | —       | Path to the workbook containing the pivot |
| output_sheet     | string | yes      | —       | Name of the pivot output sheet to refresh |
| source_file_path | string | no       | —       | Override source file                      |
| source_sheet     | string | no       | —       | Override source sheet                     |

**Algorithm:**
Loads stored pivot definitions from the hidden "_mcp_pivots" sheet, looks up the definition matching the specified output sheet, and regenerates the pivot by calling `create_pivot_table` with the stored parameters. Source file and sheet can optionally be overridden.

**Return structure:**
Contains the refreshed sheet name, source_file, source_sheet, and row count.

---

## unpivot_data (read-only)

Converts wide-form data to long-form (melting).

**Parameters:**

| Name       | Type   | Required | Default    | Description                    |
| ---------- | ------ | -------- | ---------- | ------------------------------ |
| file_path  | string | yes      | —          | Path to the workbook           |
| sheet_name | string | yes      | —          | Target sheet                   |
| id_vars    | list   | yes      | —          | Columns to keep as identifiers |
| value_vars | list   | yes      | —          | Columns to unpivot             |
| var_name   | string | no       | "Variable" | Name for the variable column   |
| value_name | string | no       | "Value"    | Name for the value column      |

**Algorithm:**
Uses pandas `melt` to convert wide-form data to long-form. Each row in the result represents a single observation from one of the unpivoted columns.

**Return structure:**
Contains data (list of dicts) and row_count.

---

## merge_datasets

Joins two sheets from the same workbook using relational join semantics.

**Parameters:**

| Name         | Type   | Required | Default | Description                                       |
| ------------ | ------ | -------- | ------- | ------------------------------------------------- |
| file_path    | string | yes      | —       | Path to the workbook                              |
| sheet1       | string | yes      | —       | Left sheet name                                   |
| sheet2       | string | yes      | —       | Right sheet name                                  |
| join_key     | string | no       | —       | Common key column name                            |
| how          | string | no       | "left"  | Join type: left, right, inner, outer              |
| output_sheet | string | no       | —       | Sheet to write merged data to                     |
| left_on      | string | no       | —       | Key column in sheet1 (when different from sheet2) |
| right_on     | string | no       | —       | Key column in sheet2 (when different from sheet1) |

**Algorithm:**
Both sheets must reside in the same workbook. Either `join_key` or both `left_on` and `right_on` are required — they must not be mixed. Logs a warning if key columns are not unique. The merge uses suffixes ("_x", "_y") for overlapping column names. Supported join types are left, right, inner, and outer.

**Return structure:**
Contains data (list of dicts) and row_count.

---

## add_computed_column

Appends a calculated column to a sheet using formulas, cumulative sums, or rolling calculations.

**Parameters:**

| Name            | Type   | Required | Default   | Description                              |
| --------------- | ------ | -------- | --------- | ---------------------------------------- |
| file_path       | string | yes      | —         | Path to the workbook                     |
| sheet_name      | string | yes      | —         | Target sheet                             |
| new_column_name | string | yes      | —         | Name for the new column                  |
| expression      | string | no       | —         | Arithmetic expression (for formula type) |
| has_header      | bool   | no       | true      | Whether the first row contains headers   |
| column_type     | string | no       | "formula" | Type: formula, cumsum, or rolling        |
| source_col      | string | no       | —         | Source column (for cumsum/rolling)       |
| window          | int    | no       | —         | Window size (for rolling)                |
| rolling_func    | string | no       | "mean"    | Rolling function: mean or sum            |

**Algorithm:**
Supports three column types:

- **formula**: the expression is validated via AST analysis, permitting only arithmetic operators, comparisons, and nine safe mathematical functions. Evaluated via pandas `eval` with the numexpr engine (falling back to the Python engine). The computed values are appended as a new column.
- **cumsum**: computes the cumulative sum of the source column and appends the result as a new column.
- **rolling**: computes a rolling mean or sum over the specified window of the source column. NaN values are written as null. Float results are rounded to six decimal places.

**Destructive:** modifies the workbook by appending a column.

---

## deduplicate_data

Removes duplicate rows from a sheet.

**Parameters:**

| Name       | Type           | Required | Default | Description                                                   |
| ---------- | -------------- | -------- | ------- | ------------------------------------------------------------- |
| file_path  | string         | yes      | —       | Path to the workbook                                          |
| sheet_name | string         | yes      | —       | Target sheet                                                  |
| columns    | list           | no       | —       | Subset of columns to check for duplicates                     |
| keep       | string or bool | no       | "first" | Which duplicate to keep: "first", "last", or false (drop all) |

**Algorithm:**
Uses pandas `drop_duplicates` with the specified keep strategy. Rewrites the sheet with the deduplicated data.

**Destructive:** overwrites sheet data.

**Return structure:**
Contains removed count and remaining row count.

---

# 9. Financial

Seven standalone tools plus one dispatcher for financial computations.

## goal_seek

Finds the input value that makes an expression equal a target value, using numerical root-finding.

**Parameters:**

| Name           | Type   | Required | Default | Description                                       |
| -------------- | ------ | -------- | ------- | ------------------------------------------------- |
| file_path      | string | yes      | —       | Path to the workbook                              |
| sheet_name     | string | yes      | —       | Target sheet                                      |
| variable_cell  | string | yes      | —       | Cell reference to write the found value to        |
| expression     | string | yes      | —       | Mathematical expression using "x" as the variable |
| target_value   | float  | yes      | —       | Desired result of the expression                  |
| initial_value  | float  | no       | 0       | Starting guess for the solver                     |
| tolerance      | float  | no       | 1e-6    | Convergence tolerance                             |
| max_iterations | int    | no       | 1000    | Maximum solver iterations                         |

**Algorithm:**
The expression is validated via an AST whitelist that permits only arithmetic operators, comparisons, and nine safe mathematical functions. Only "x" is permitted as a variable name. The solver uses scipy's `root_scalar` with the secant method (a quasi-Newton root-finding algorithm). It defines the objective function as `eval(expression) - target_value` and seeks the root. If the initial value is zero, the second starting point defaults to 0.1. The found value is written to the specified cell in the workbook.

**Return structure — GoalSeekResult:**
Contains variable_cell, found_value, achieved_result, target_value, converged (bool), and iterations.

---

## loan_amortization (read-only)

Generates a full loan amortisation schedule.

**Parameters:**

| Name              | Type  | Required | Default | Description                       |
| ----------------- | ----- | -------- | ------- | --------------------------------- |
| principal         | float | yes      | —       | Loan principal amount             |
| annual_rate       | float | yes      | —       | Annual interest rate as a decimal |
| years             | float | yes      | —       | Loan term in years                |
| payments_per_year | int   | no       | 12      | Number of payments per year       |

**Algorithm:**
Computes the periodic interest rate as annual_rate divided by payments_per_year, and the total number of periods as years multiplied by payments_per_year. Calculates the fixed periodic payment using numpy-financial's pmt function. Then iterates through all periods: for each period, interest equals the remaining balance multiplied by the periodic rate, principal paid equals the payment minus interest, and the balance is reduced by the principal paid (clamped to zero to avoid floating-point underflow).

**Return structure:**
Contains monthly_payment, total_interest, total_paid, total_periods, periods_shown, schedule (list of period/payment/principal/interest/balance entries, all rounded to two decimal places), and a truncated flag.

---

## dcf_analysis (read-only)

Performs discounted cash flow analysis with terminal value estimation.

**Parameters:**

| Name                 | Type           | Required | Default | Description                |
| -------------------- | -------------- | -------- | ------- | -------------------------- |
| cash_flows           | list of floats | yes      | —       | Projected cash flows       |
| discount_rate        | float          | yes      | —       | Discount rate as a decimal |
| terminal_growth_rate | float          | no       | 0.02    | Long-term growth rate      |
| initial_investment   | float          | no       | 0       | Upfront investment amount  |

**Algorithm:**
Computes the present value of each cash flow as CF_i divided by (1 + r) raised to the power (i + 1). The terminal value is estimated via the Gordon Growth Model: the last cash flow multiplied by (1 + g) divided by (r - g). Raises an error if the discount rate is less than or equal to the terminal growth rate. Enterprise value equals the total present value of cash flows plus the present value of the terminal value. Net value subtracts the initial investment. IRR is computed via numpy-financial (returns null on failure).

**Return structure:**
Contains pv_cash_flows list, total_pv, terminal_value, pv_terminal_value, enterprise_value, net_value, and irr.

---

## budget_variance_analysis

Compares budgeted versus actual figures and categorises variances.

**Parameters:**

| Name            | Type   | Required | Default | Description                      |
| --------------- | ------ | -------- | ------- | -------------------------------- |
| file_path       | string | yes      | —       | Path to the workbook             |
| sheet_name      | string | yes      | —       | Target sheet                     |
| category_column | string | yes      | —       | Column letter for category names |
| budget_column   | string | yes      | —       | Column letter for budget values  |
| actual_column   | string | yes      | —       | Column letter for actual values  |
| header_row      | int    | no       | —       | Header row number                |
| output_file     | string | no       | —       | File to write results to         |

**Algorithm:**
Opens the workbook in data_only mode. For each row, computes variance as actual minus budget, and variance percentage as (variance divided by budget) multiplied by 100. Status is classified as "on_budget" if the absolute variance percentage is less than 0.5%, otherwise "over_budget" or "under_budget" as appropriate. Rows with any null value are silently skipped.

**Return structure:**
Contains an items list, summary totals, and output_file path.

---

## financial_ratio_analysis (read-only, no file I/O)

Computes standard financial ratios from provided data.

**Parameters:**

| Name                | Type | Required | Default | Description                                      |
| ------------------- | ---- | -------- | ------- | ------------------------------------------------ |
| financial_data      | dict | yes      | —       | Dictionary mapping metric names to values        |
| industry_benchmarks | dict | no       | —       | Optional dictionary of industry benchmark values |

**Algorithm:**
Computes ten standard ratios: current_ratio, quick_ratio, debt_to_equity, return on equity, return on assets, gross_margin, operating_margin, net_margin, asset_turnover, and interest_coverage. Each ratio is only computed when both its numerator and denominator keys are present in the input data. Division by zero yields a null value with an error message. When industry benchmarks are provided, each ratio is compared: "at_benchmark" if within 5% relative difference, otherwise "above" or "below".

**Return structure:**
Contains a ratios dict where each entry holds a value, optional error message, benchmark value, and comparison result.

---

## break_even_analysis (read-only, no file I/O)

Calculates the break-even point for a product or service.

**Parameters:**

| Name                   | Type  | Required | Default | Description                           |
| ---------------------- | ----- | -------- | ------- | ------------------------------------- |
| fixed_costs            | float | yes      | —       | Total fixed costs (must be >= 0)      |
| price_per_unit         | float | yes      | —       | Selling price per unit (must be > 0)  |
| variable_cost_per_unit | float | yes      | —       | Variable cost per unit (must be >= 0) |

**Algorithm:**
Computes the contribution margin as price minus variable cost. Requires a positive contribution margin. Break-even units equal fixed costs divided by the contribution margin. Break-even revenue equals break-even units multiplied by the price.

**Return structure:**
Contains break_even_units, break_even_revenue, contribution_margin, and contribution_margin_ratio.

---

## create_sensitivity_table

Creates a one- or two-variable sensitivity analysis table in a workbook.

**Parameters:**

| Name        | Type   | Required | Default | Description                         |
| ----------- | ------ | -------- | ------- | ----------------------------------- |
| file_path   | string | yes      | —       | Path to the workbook                |
| sheet_name  | string | yes      | —       | Target sheet                        |
| output_cell | string | yes      | —       | Cell to start writing results       |
| expression  | string | yes      | —       | Mathematical expression to evaluate |
| var1_name   | string | yes      | —       | First variable name                 |
| var1_values | list   | yes      | —       | Values for the first variable       |
| var2_name   | string | no       | —       | Second variable name                |
| var2_values | list   | no       | —       | Values for the second variable      |

**Algorithm:**
The expression is validated via AST analysis, permitting only the declared variable names. For a one-variable table, evaluates the expression for each value of var1. For a two-variable table, uses a nested loop over var2 and var1 to produce a two-dimensional grid. Results are written to the workbook starting at the output cell, including a header row.

**Return structure:**
Contains expression, var1, var1_values, var2, var2_values, table, output_cell, and file_path.

---

## time_value_calc (dispatcher: operation)

A dispatcher tool for time-value-of-money calculations and depreciation.

**Operations:**

**fv (future value)** — computes the future value of an investment using numpy-financial's fv function. Parameters include rate, nper, pmt, pv, and when (timing of payments).

**pv (present value)** — computes the present value using numpy-financial's pv function with the same parameter set.

**nper (number of periods)** — computes the number of periods required using numpy-financial's nper function.

**rate (periodic interest rate)** — computes the periodic interest rate using numpy-financial's rate function. Raises an error if the result is NaN (suggesting a different initial guess). Canonicalises IEEE -0.0 to 0.0.

**depreciation** — supports three methods:
- **straight_line**: (cost minus salvage) divided by useful life.
- **sum_of_years**: accelerated depreciation based on the sum-of-years'-digits method.
- **double_declining**: double-declining-balance method.
For sum_of_years and double_declining, a period parameter is required and must be in the range [1, life].

**irr (internal rate of return)** — computes IRR using numpy-financial. Requires at least two values with at least one negative and one positive cash flow.

---

# 10. Data Cleaning

Three standalone tools plus one dispatcher for data cleansing and CSV operations.

## data_cleaner

Applies a pipeline of data cleaning operations to a sheet.

**Parameters:**

| Name                  | Type            | Required | Default | Description                                                |
| --------------------- | --------------- | -------- | ------- | ---------------------------------------------------------- |
| file_path             | string          | yes      | —       | Path to the workbook                                       |
| sheet_name            | string          | yes      | —       | Target sheet                                               |
| operations            | list of strings | no       | all 7   | Operations to apply                                        |
| columns               | list            | no       | —       | Subset of columns to target                                |
| preview               | bool            | no       | false   | Preview mode (no writes)                                   |
| output_file           | string          | no       | —       | Output file path                                           |
| header_row            | int             | no       | —       | Header row number                                          |
| fill_missing_strategy | string          | no       | "value" | Strategy for the fill_missing operation                    |
| fill_value            | any             | no       | —       | Literal value for fill_missing when using "value" strategy |

**Seven operations (executed in the order supplied):**

1. **trim_whitespace** (alias "trim"): strips leading and trailing whitespace from string cells.
2. **remove_empty_rows**: drops rows where all target columns are null or empty.
3. **remove_empty_columns**: drops columns where every cell is null or whitespace-only.
4. **normalize_text**: strips whitespace, lowercases text, and collapses internal whitespace to single spaces.
5. **fix_numbers**: strips currency symbols (dollar, euro, pound) and commas, then converts to integer or float.
6. **remove_duplicates**: drops duplicate rows, keeping the first occurrence.
7. **fill_missing**: fills null values using one of: value (literal), ffill (forward fill), bfill (backward fill), mean (numeric columns only), median (numeric columns only), or mode.

Operations run sequentially, so earlier operations affect later ones. For example, running normalize_text before remove_duplicates catches case-insensitive duplicates.

Preview mode returns up to ten before/after diffs (sample_changes) without writing to disc.

**Return structure:**
Contains operations_applied, changes dict, rows_before, rows_after, preview_only flag, and sample_changes (if preview).

---

## split_column

Splits a column into multiple new columns by a delimiter.

**Parameters:**

| Name          | Type   | Required | Default | Description                  |
| ------------- | ------ | -------- | ------- | ---------------------------- |
| file_path     | string | yes      | —       | Path to the workbook         |
| sheet_name    | string | yes      | —       | Target sheet                 |
| column        | string | yes      | —       | Column letter or header name |
| delimiter     | string | no       | ","     | Delimiter to split on        |
| new_columns   | list   | no       | —       | Names for the new columns    |
| drop_original | bool   | no       | true    | Remove the original column   |
| output_file   | string | no       | —       | Output file path             |
| header_row    | int    | no       | —       | Header row number            |

**Algorithm:**
Splits column values by the delimiter into multiple new columns. The new columns are inserted immediately after the original column position. If the delimiter never appears in any value, a single new column is produced.

**Return structure:**
Contains new_columns list, rows_affected count, and output_file path.

---

## parse_date_column

Parses and reformats date values in a column.

**Parameters:**

| Name          | Type   | Required | Default    | Description                                         |
| ------------- | ------ | -------- | ---------- | --------------------------------------------------- |
| file_path     | string | yes      | —          | Path to the workbook                                |
| sheet_name    | string | yes      | —          | Target sheet                                        |
| column        | string | yes      | —          | Column to parse                                     |
| output_column | string | no       | —          | Destination column (defaults to overwriting source) |
| output_format | string | no       | "%Y-%m-%d" | Output date format string                           |
| dayfirst      | bool   | no       | false      | Interpret ambiguous dates as day-first              |
| header_row    | int    | no       | —          | Header row number                                   |

**Algorithm:**
For each cell, ISO-format strings are parsed without the dayfirst flag (since they are unambiguous), while other date strings are parsed via dateutil.parser with the dayfirst flag applied. Parse failures become null values.

**Destructive:** may overwrite the source column.

**Return structure:**
Contains column name, parsed_count, failed_count, and output_column.

---

## csv_ops (dispatcher: action)

A dispatcher tool for CSV file operations.

**preview** — reads the first N rows of a CSV file.

Parameters include file_path, rows (default 10), delimiter, and encoding (default utf-8). On UnicodeDecodeError, automatically falls back to latin-1 encoding. Returns headers, rows (list of lists), and total_rows.

**to_xlsx** — converts a CSV file to an Excel workbook.

Parameters include csv_path (or file_path), xlsx_path (or output_path), delimiter, and encoding. Uses pandas read_csv followed by to_excel with the openpyxl engine.

**to_csv** — exports a worksheet to a CSV file.

Parameters include file_path, sheet_name, output_path, delimiter, and encoding. Uses pandas read_excel followed by to_csv.

---

# 11. Statistical

Four standalone tools for statistical modelling and optimisation.

## run_regression

Performs ordinary least squares (OLS) regression on sheet data.

**Parameters:**

| Name         | Type   | Required | Default             | Description                  |
| ------------ | ------ | -------- | ------------------- | ---------------------------- |
| file_path    | string | yes      | —                   | Path to the workbook         |
| sheet_name   | string | yes      | —                   | Target sheet                 |
| y_column     | string | yes      | —                   | Dependent variable column    |
| x_columns    | list   | yes      | —                   | Independent variable columns |
| output_sheet | string | no       | "Regression Output" | Sheet for results            |
| output_file  | string | no       | —                   | Output file path             |
| header_row   | int    | no       | —                   | Header row number            |

**Algorithm:**
Requires at least (number of x_columns + 2) valid data points. The primary path uses statsmodels OLS: adds a constant column, fits the model, and extracts coefficients, R-squared, adjusted R-squared, residual and total sum of squares, standard errors, t-values, p-values, F-statistic, confidence intervals, and predictions. If statsmodels is unavailable, a fallback path uses numpy least-squares to compute coefficients, R-squared, and adjusted R-squared manually — but does not produce standard errors, t-values, p-values, or F-statistic.

Writes results to the output sheet including R-squared, adjusted R-squared, sample size, sum of squares, F-statistic, and a coefficients table. Builds an equation string in the form "Y = intercept + coeff1 * col1 + coeff2 * col2 ...".

**Return structure — RegressionResult:**
Contains all computed statistics. Some fields are only present when statsmodels is available.

---

## run_exponential_smoothing

Applies exponential smoothing methods for time-series analysis.

**Parameters:**

| Name               | Type   | Required | Default  | Description                                            |
| ------------------ | ------ | -------- | -------- | ------------------------------------------------------ |
| file_path          | string | yes      | —        | Path to the workbook                                   |
| sheet_name         | string | yes      | —        | Target sheet                                           |
| value_column       | string | yes      | —        | Column containing time-series values                   |
| alpha              | float  | no       | 0.3      | Smoothing level parameter                              |
| output_column      | string | no       | —        | Column to write smoothed values to                     |
| header_row         | int    | no       | —        | Header row number                                      |
| method             | string | no       | "simple" | Method: simple, holt, or holt_winters                  |
| seasonal_periods   | int    | no       | —        | Number of seasonal periods (required for holt_winters) |
| forecast_steps     | int    | no       | 0        | Number of future periods to forecast                   |
| output_file        | string | no       | —        | Output file path                                       |
| smoothing_trend    | float  | no       | —        | Trend smoothing parameter                              |
| smoothing_seasonal | float  | no       | —        | Seasonal smoothing parameter                           |

**Algorithm:**
Supports three methods:

- **simple**: single exponential smoothing using statsmodels SimpleExpSmoothing. Fitted with smoothing_level set to alpha and optimisation disabled.
- **holt**: double exponential smoothing with trend component. Uses statsmodels Holt. Fitted with smoothing_level set to alpha and smoothing_trend if provided.
- **holt_winters**: triple exponential smoothing with trend and seasonality. Uses statsmodels ExponentialSmoothing with the specified seasonal_periods. Fitted with smoothing_level, smoothing_trend, and smoothing_seasonal parameters.

Appends the specified number of forecast steps as future predictions. Writes smoothed values and forecasts to the output column in the workbook.

**Return structure:**
Contains method, alpha, values_count, output information, and forecast count.

---

## run_solver

Solves constrained optimisation problems using mathematical programming.

**Parameters:**

| Name                 | Type   | Required | Default | Description                                          |
| -------------------- | ------ | -------- | ------- | ---------------------------------------------------- |
| file_path            | string | yes      | —       | Path to the workbook                                 |
| sheet_name           | string | yes      | —       | Target sheet                                         |
| objective_expression | string | yes      | —       | Expression to minimise or maximise                   |
| variable_cells       | dict   | yes      | —       | Maps cell references to {lower, upper} bound objects |
| constraints          | list   | yes      | —       | List of {expression, type} constraint definitions    |
| maximize             | bool   | no       | false   | Maximise instead of minimise                         |
| tolerance            | float  | no       | 1e-6    | Convergence tolerance                                |
| max_iterations       | int    | no       | 1000    | Maximum iterations                                   |

**Algorithm:**
Cell references within expressions are sanitised to valid Python identifiers. All expressions are validated against the safe expression AST whitelist. Initial values are read from the workbook cells, falling back to the midpoint of the specified bounds if a cell is empty.

The objective function evaluates the remapped expression. When maximising, the result is negated (converting the problem to minimisation). Constraints are parsed by splitting on comparison operators (<=, >=, ==, !=, <, >) and converted to scipy convention: inequality constraints require the function value to be non-negative, and equality constraints require it to be zero. Note that != is treated identically to == (as an equality constraint).

Uses scipy.optimize.minimize with the SLSQP (Sequential Least-Squares Quadratic Programming) method. Solved values are written back to the workbook cells.

**Return structure — SolverResult:**
Contains found_values (cell-to-value mapping, rounded to six decimal places), objective_value, converged flag, iterations, and solver message.

---

## correlation_matrix (read-only)

Computes a Pearson correlation matrix for numeric columns.

**Parameters:**

| Name       | Type   | Required | Default | Description                  |
| ---------- | ------ | -------- | ------- | ---------------------------- |
| file_path  | string | yes      | —       | Path to the workbook         |
| sheet_name | string | yes      | —       | Target sheet                 |
| columns    | list   | no       | —       | Subset of columns to include |
| header_row | int    | no       | —       | Header row number            |

**Algorithm:**
Computes the Pearson correlation matrix for all numeric columns (or the specified subset) using pandas `corr()`.

**Return structure:**
Contains a matrix (dict of dicts) and the list of columns.

---

# 12. Governance

Four dispatcher tools for protection, validation, conditional formatting, and document properties.

## protection (dispatcher: action)

Manages sheet-level and workbook-level protection.

**protect_sheet** — enables sheet protection with a password and configurable permission flags. Nine permission flags are supported: allow_formatting_cells, allow_formatting_columns, allow_formatting_rows, allow_insert_columns, allow_insert_rows, allow_delete_columns, allow_delete_rows, allow_sort, and allow_filter. All default to false. These map to the corresponding openpyxl SheetProtection attributes (formatCells, formatColumns, and so on).

**unprotect_sheet** — disables sheet protection. Clears the password hash directly via a private attribute to avoid triggering a set_password(None) call, which would otherwise set an empty-string password.

**protect_cells** — locks a specific range whilst optionally unlocking other ranges. Sets cell protection to locked for the specified locked range, and to unlocked for each range in the unlocked list. Single-cell references are normalised to range format (e.g. "A1" becomes "A1:A1"). Cell locking only takes effect when sheet protection is also enabled.

**protect_workbook** — protects the workbook structure and/or windows with an optional password. Sets the corresponding security attributes on the workbook object.

**unprotect_workbook** — clears structure lock, windows lock, and password. Directly clears five internal attributes (password hash, algorithm, hash value, salt, and spin count) to fully remove all protection metadata.

---

## data_validation (dispatcher: action)

Manages in-cell data validation rules.

**dropdown** — adds an in-cell dropdown list. Accepts either a list of option strings (serialised as quoted comma-separated values in the formula1 attribute) or a source_range reference. The source_range takes precedence over the options list when both are provided.

**numeric** — restricts input to numbers. Auto-detects the validation type: "whole" for values that are integer floats, "decimal" for non-integer values. Requires value2 for the between and notBetween operators.

**date** — restricts input to dates within specified bounds. The same between/notBetween requirement for value2 applies.

**formula** — applies custom formula-based validation. Returns a dict containing the range, formula, and validation_type.

**remove** — removes validation rules. Uses exact string matching on the sqref attribute — partial range overlaps will not match.

All actions support: allow_blank, error_style (stop, warning, or information), error_title, error_message, prompt_title, and prompt_message.

---

## conditional_format (dispatcher: action)

Manages conditional formatting rules on worksheets.

**apply** — applies colour-scale, two-colour scale, data-bar, or icon-set rules. Three-colour scales use percentile thresholds at 10, 50, and 90. Two-colour scales use percentile thresholds at 10 and 90. Data bars use percentile range 10 to 90. Icon sets use values 33 and 67 as percent thresholds.

**highlight** — adds a CellIsRule with a comparison operator and custom font and background colours.

**formula_rule** — adds a FormulaRule driven by a custom formula, with custom styling.

**remove** — removes conditional formatting rules. With no range specified, clears ALL conditional formatting on the sheet. With a specific range, matches by uppercase string comparison of the range reference.

**top_bottom** — highlights top-N or bottom-N values (absolute count or percentage). Validates that the rank is greater than zero and, when in percent mode, does not exceed 100.

**above_below_average** — highlights cells above or below the column average, with optional equal-to-average inclusion.

**list** — returns all conditional formatting rules on the sheet, including range, type, priority, formula, operator, and stopIfTrue.

---

## doc_properties (dispatcher: action)

Reads and configures document-level properties.

**get** (read-only) — returns eleven document properties: title, creator, description, subject, keywords, category, lastModifiedBy, created (ISO format), modified (ISO format), company, and version.

**set_calc_mode** — sets the workbook calculation mode. Valid modes are "auto", "manual", and "autoNoTable". Creates CalcProperties if not already present on the workbook.

---

# 13. Metadata

Five dispatcher tools for comments, hyperlinks, scenarios, named ranges, and tables.

## comment (dispatcher: action)

Manages cell comments.

**add** — creates or overwrites a cell comment. Author defaults to "Excel MCP". Uses the openpyxl Comment object assigned to the cell's comment attribute.

**read** — returns CommentInfo (cell_ref, text, author) or null if no comment exists on the cell.

**delete** — sets the cell's comment attribute to null.

**list** — scans the entire used range and returns all CommentInfo entries. May miss comments that fall outside the worksheet's used range boundaries.

---

## hyperlink (dispatcher: action)

Manages cell hyperlinks.

**add** — attaches a URL hyperlink to a cell. If display_text is provided, it overwrites the cell value. The tooltip is set after hyperlink assignment. Uses openpyxl's automatic Hyperlink object creation from string assignment.

**read** — returns the hyperlink target, location (internal reference), tooltip, and display_text (cell value).

**delete** — sets the cell's hyperlink attribute to null. Does NOT clear the cell's display value.

**list** — scans the entire sheet extent and returns HyperlinkInfo entries (cell_ref, target, location, tooltip).

---

## scenario (dispatcher: action)

Manages what-if scenarios stored as hidden metadata.

**add** — saves a named what-if scenario with nested cell values (structured as sheet name to cell-to-value mappings). Validates the cell_values structure to catch flat dict mistakes and verifies that all referenced sheet names exist. Persists all scenarios to a hidden worksheet named "_mcp_scenarios" as a JSON blob in cell A1. Adding a scenario with an existing name silently overwrites it. No delete action is available.

**list** — returns all stored ScenarioInfo entries. Opens the workbook in read-only mode.

**apply** — writes a scenario's stored values back to the workbook cells. Returns a ScenarioApplyResult with cells_updated count and per-cell change details.

**Persistence mechanism:** all scenarios are stored as a single JSON string in one cell of a hidden sheet. Gracefully returns an empty dict on malformed JSON without surfacing an error.

---

## named_range (dispatcher: action)

Manages workbook-scoped and sheet-scoped named ranges.

**list** — returns both global (workbook-scoped) and sheet-scoped named ranges. May produce duplicates for sheet-scoped names in older openpyxl versions.

**create** — creates a DefinedName with the specified attr_text (range string). Supports sheet-scoped ranges via localSheetId (a zero-based sheet index).

**delete** — removes a named range by name from the workbook-level definitions.

**update** — deletes and recreates the named range with a new destination, preserving the original scope (localSheetId).

---

## table (dispatcher: action)

Manages Excel tables (ListObjects).

**create** — creates an openpyxl Table with TableStyleInfo. The default style is "TableStyleMedium9" with row stripes enabled.

**list** — returns TableInfo (name, ref, style) for all tables on the sheet.

**resize** — updates the table's ref attribute to a new range. No validation is performed on overlap with other tables.

**totals** — toggles the totals row. When enabling: extends the table ref by one row, sets totalsRowCount, and writes SUBTOTAL formulas with function IDs in the 101–110 range (the ignoring-hidden-rows variant). Supported functions are sum (109), count (103), average (101), max (104), min (105), countNums (102), stdDev (107), var (110), and none. When disabling: clears the totals row cells, shrinks the table ref, and clears each column's totalsRowFunction.

**data** — reads all table data. Returns table_name, ref, headers, rows, and row_count.

**convert_to_range** — removes the table definition whilst preserving data. Opens the workbook a second time with data_only to read cached values. Replaces any cells containing structured references (detected via regex) with their cached computed values. Deletes the table from the worksheet's table list. Note: cached values may be null if the workbook was never calculated in Excel.

---

# 14. Multi-File Operations

One dispatcher tool with four actions for cross-workbook operations.

## multi_file (dispatcher: action)

Operates across multiple workbook files. All multi-file tools iterate files sequentially without parallelism.

**aggregate** — aggregates a numeric column across multiple workbooks.

Parameters include file_paths, column, operation (sum, mean, min, max, or count), sheet_name, header_row, and output_file. Per file: reads the sheet, coerces the column to numeric (dropping NaN values), and computes the aggregate. The global aggregate is computed from ALL individual values — not as a mean-of-means for the "mean" operation, ensuring correct weighting. Returns column, operation, per-file results, aggregate value, and total_files.

**filter** — filters rows across multiple workbooks.

Parameters include file_paths, column, operator, value, sheet_name, header_row, and output_file. Supported operators are equals, not_equals, greater_than, less_than, greater_than_or_equal, less_than_or_equal, and contains. Aliases (==, !=, and so on) are auto-mapped. String operators cast to string comparison. Numeric operators coerce values with errors dropped. The "contains" operator is case-insensitive. Matched rows are tagged with the source file path. Returns per-file results with matched data, total_matched count, and total_files.

**validate** — checks schema and data consistency across files.

Phase 1 (schema): verifies that the key_column exists in every file. If check_columns are provided, verifies those exist as well. If not provided, computes the column union across all files and reports any missing columns. Phase 2 (referential integrity): builds a union of all key values and reports missing keys per file. If check_columns are provided, cross-file value comparison identifies mismatches for shared keys. Returns consistent (bool), total_keys, total_files, schema_mismatches, missing_keys, and mismatched_values.

**compare** — diffs two workbooks.

Parameters include file_a, file_b, sheet_name, sheet_name_b (for cross-sheet comparison), and output_file. Opens both workbooks with data_only mode, comparing cached values rather than formulas — formula-only differences are invisible. Auto-detects common sheets if no sheet_name is specified. Performs cell-by-cell comparison over the bounding rectangle of both sheets. Returns a differences list (sheet, cell, value_a, value_b), total_differences count, sheets_compared, and identical flag.

---

# 15. Custom Code & Images

Two standalone tools for sandboxed code execution and image insertion.

## execute_custom_code

Executes user-provided Python code in a sandboxed environment against workbook data.

**Parameters:**

| Name        | Type   | Required | Default     | Description                    |
| ----------- | ------ | -------- | ----------- | ------------------------------ |
| file_path   | string | yes      | —           | Path to the workbook           |
| code        | string | yes      | —           | Python code to execute         |
| sheet       | string | no       | first sheet | Target sheet                   |
| output_file | string | no       | input file  | File to write modified data to |

**Five-step pipeline:**

1. **File validation**: validates that the path exists and has an allowed file extension.
2. **AST static analysis**: parses the code into an abstract syntax tree. Blocks all imports, dunder attribute access, dangerous builtins (exec, eval, compile, open, \_\_import\_\_, globals, locals, getattr, setattr, delattr, vars, dir, breakpoint), module attribute access for os, sys, subprocess, shutil, and pathlib, and approximately 41 pandas and numpy I/O methods (read_csv, to_excel, read_parquet, and similar).
3. **Data loading**: reads the file with pandas using the calamine engine.
4. **Sandboxed execution**: runs the code via exec() with a restricted namespace containing only df (the DataFrame), pd (pandas), np (numpy), and result (output variable). Builtins are replaced with 26 safe functions (len, range, enumerate, zip, map, filter, sorted, reversed, min, max, sum, abs, round, basic type constructors, isinstance, type, print, any, all) plus four exception types.
5. **Result processing**: if the user set a "result" variable, DataFrame results are written to the output file and other types are serialised. If result is null, the tool checks whether df was modified (via identity and equality comparison) and writes the modified DataFrame if it has changed.

**Serialisation rules:** DataFrames of 50 rows or fewer return full data; those exceeding 50 rows return a 10-row preview. Series, numpy scalars, and arrays are coerced to native Python types. Unrecognised types are stringified.

**Limitations:** does not restrict CPU or memory — runaway loops are possible. The print() function's output is not captured (lost to stdout, which is reserved for the MCP protocol).

**Return structure:**
Contains status ("success" or "error"), message, and an optional result.

---

## insert_image

Embeds an image into a worksheet.

**Parameters:**

| Name       | Type   | Required | Default | Description               |
| ---------- | ------ | -------- | ------- | ------------------------- |
| file_path  | string | yes      | —       | Path to the workbook      |
| sheet      | string | yes      | —       | Target sheet              |
| image_path | string | yes      | —       | Path to the image file    |
| cell       | string | yes      | —       | Anchor cell reference     |
| width      | int    | no       | —       | Width override in pixels  |
| height     | int    | no       | —       | Height override in pixels |

**Supported formats:** PNG, JPEG, GIF, and BMP.

**Algorithm:**
Uses the openpyxl Image class, which uses Pillow under the hood to read image dimensions. Width and height parameters override the native pixel dimensions. The image is embedded in the xlsx package. Animated GIFs have only their first frame embedded. No maximum file size validation is performed.

**Limitations:** only insertion is supported — there is no list, read, delete, or resize functionality for existing images.

**Return structure:**
Contains status, message, and image_path.

---

# 16. File Transfer

Three tools providing file upload, download, and session management for remote MCP clients operating over HTTP.

## upload_file

Uploads a spreadsheet file for server-side processing from either Base64-encoded file bytes or a remote HTTP/HTTPS URL. Supports both single-file and batch uploads.

**Parameters:**

| Name         | Type                     | Required | Default         | Description                                                         |
| ------------ | ------------------------ | -------- | --------------- | ------------------------------------------------------------------- |
| file_content | string \| list\[string\] | yes      | —               | Base64-encoded file bytes OR HTTP/HTTPS URL pointing to the file    |
| filename     | string \| list\[string\] | no       | "workbook.xlsx" | Filename hint used to determine file extension (e.g. "report.xlsx") |

**Algorithm:**
1. **Input resolution**: delegates to `resolve_to_local()` in `utils/file_resolver.py`.
   - If input starts with `http://` or `https://`, fetches the file via `httpx.get()` (with a 30-second timeout) and writes to a temporary file.
   - If input is Base64 (or a data URI), decodes the bytes and writes to a temporary file.
   - If input is an existing local file path, validates the path directly.
2. **Session registration**: registers the local path in `session_store`. Temporary files are marked for lifecycle tracking and scheduled for automatic deletion after 1 hour.
3. **Batch handling**: when `file_content` is a list, processes each item sequentially and validates that list lengths match if `filename` is also provided as a list.

**Tool Annotations:**
`read_only_hint=False`, `destructive_hint=False`

**Return structure:**
- Single upload: mapping with `session_id`, `file_path`, and `message`.
- Batch upload: mapping with `files` (list of item dicts), `count`, and `message`.

---

## download_file (read-only)

Downloads a file from the server as Base64-encoded content. Typically used after mutating operations to retrieve the updated workbook on remote clients.

**Parameters:**

| Name      | Type   | Required | Default | Description                                               |
| --------- | ------ | -------- | ------- | --------------------------------------------------------- |
| file_path | string | yes      | —       | Server-side local path to the file to encode and download |

**Algorithm:**
1. Validates that the file exists and is an allowed spreadsheet format via `validate_file_path(must_exist=True)`.
2. Reads the file in binary mode and encodes it to a Base64 ASCII string via `encode_file_to_base64()`.
3. Measures file size via `os.path.getsize()`.

**Tool Annotations:**
`read_only_hint=True`

**Return structure:**
Mapping containing `file_content` (Base64 string), `filename` (basename of file), and `size_bytes` (integer).

---

## release_file

Releases a temporary session file and deletes it from the server's temporary storage, freeing server disk space.

**Parameters:**

| Name       | Type   | Required | Default | Description                                         |
| ---------- | ------ | -------- | ------- | --------------------------------------------------- |
| session_id | string | yes      | —       | The session ID returned previously by `upload_file` |

**Algorithm:**
Calls `session_store.delete(session_id)`. If the session exists and represents a temporary file, the file is unlinked from the file system and purged from active session tracking.

**Tool Annotations:**
`read_only_hint=False`, `destructive_hint=True`

**Return structure:**
Mapping containing `success` (bool) and `message` (string confirmation).

---

# References

1. Model Context Protocol specification — https://modelcontextprotocol.io/
2. MCP Python SDK & MCPServer — https://github.com/modelcontextprotocol/python-sdk
3. openpyxl documentation — https://openpyxl.readthedocs.io/
4. pandas documentation — https://pandas.pydata.org/docs/
5. python-calamine — https://pypi.org/project/python-calamine/
6. numpy-financial — https://numpy.org/numpy-financial/
7. scipy.optimize reference — https://docs.scipy.org/doc/scipy/reference/optimize.html
8. statsmodels OLS — https://www.statsmodels.org/stable/generated/statsmodels.regression.linear_model.OLS.html
9. statsmodels exponential smoothing — https://www.statsmodels.org/stable/generated/statsmodels.tsa.holtwinters.ExponentialSmoothing.html
10. Python ast module — https://docs.python.org/3/library/ast.html
11. Pydantic v2 — https://docs.pydantic.dev/latest/
12. Pillow (PIL) — https://pillow.readthedocs.io/
13. difflib.SequenceMatcher — https://docs.python.org/3/library/difflib.html
14. openpyxl chart classes — https://openpyxl.readthedocs.io/en/stable/charts/introduction.html
15. openpyxl data validation — https://openpyxl.readthedocs.io/en/stable/validation.html
16. openpyxl conditional formatting — https://openpyxl.readthedocs.io/en/stable/formatting.html
17. Excel SUBTOTAL function codes — https://support.microsoft.com/en-us/office/subtotal-function-7b027003-f060-4b71-9e04-889d4acdbac3
18. OWASP Code Injection — https://owasp.org/www-community/attacks/Code_Injection
19. HTTPX documentation — https://www.python-httpx.org/
