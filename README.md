# Packing List Extractor

A Streamlit application that extracts structured data from packing list PDFs, lets you fix merged cells, rename columns, and export clean Excel files.

---

## Table of Contents

- [Dependencies](#dependencies)
- [Architecture Overview](#architecture-overview)
- [Module Reference](#module-reference)
  - [Module 1: Pattern Inference](#module-1-pattern-inference)
  - [Module 2: Table-Based Extraction](#module-2-table-based-extraction)
  - [Module 3: Excel Export](#module-3-excel-export)
  - [Module 4: PDF Preview](#module-4-pdf-preview)
  - [Module 5: Streamlit UI Helpers](#module-5-streamlit-ui-helpers)
  - [Module 6: Main Application Flow](#module-6-main-application-flow)
- [Data Flow](#data-flow)
- [Session State Keys](#session-state-keys)

---

## Dependencies

| Package | Version | Role |
|---|---|---|
| `streamlit` | >=1.30.0 | Web application framework |
| `pdfplumber` | >=0.10.0 | PDF parsing and table extraction |
| `pandas` | >=2.0.0 | DataFrame manipulation |
| `openpyxl` | >=3.1.0 | Excel file generation and formatting |

---

## Architecture Overview

The application is organised into six functional modules:

| Module | Lines | Purpose |
|---|---|---|
| Pattern Inference | 25–81 | Converts a user-provided example item number into a regex pattern |
| Table-Based Extraction | 88–172 | Extracts raw table data from PDF, identifies item rows, detects headers |
| Excel Export | 179–269 | Builds a formatted `.xlsx` file with auto-detected numeric formatting |
| PDF Preview | 276–286 | Renders a PDF page as a PNG image for the in-app reference viewer |
| Streamlit UI Helpers | 293–327 | CSS injection, step headers, and metric card HTML generators |
| Main Application | 330–622 | The 5-step Streamlit workflow: sidebar, extract, rename, merge, export |

---

## Module Reference

### Module 1: Pattern Inference

Converts a human-friendly example item number (e.g. `SC-01`, `1`) into a regular expression pattern, so users never need to write regex themselves.

#### `example_to_regex(example: str) -> str`

Converts a user-provided example item number into a flexible regex pattern.

**Parameters:**
- `example` — A single example item number (e.g. `"SC-01"`, `"1"`, `"ABC-123"`)

**Returns:** A regex pattern string that matches the example and all items with the same format.

**Internal logic:**
1. Strips whitespace; returns `\d+` if empty.
2. Iterates character by character: digits become `\d+`, letter runs become escaped literals, separators (`- . _ /` space) become `[\s\-._/]*` (optional match).
3. Injects an optional separator between adjacent letter and digit groups — so `"SC01"` also matches `"SC-01"`.
4. Deduplicates consecutive optional-separator groups.
5. Validates via `re.fullmatch()`; falls back to a simpler escaped pattern if validation fails.

#### `describe_pattern(example: str) -> str`

Generates a short human-readable description of the detected pattern (e.g. `"letters + numbers + dash"`), shown as a confirmation badge in the sidebar.

**Parameters:**
- `example` — The same example string the user typed.

**Returns:** A descriptive string like `"letters + numbers + dash"`.

---

### Module 2: Table-Based Extraction

The core extraction engine. Uses `pdfplumber`'s built-in table detection to reconstruct the table grid from structural PDF elements. Handles different layouts, multi-line cell content, and most merged cells automatically.

#### `clean_cell(val) -> str`

Normalises a single cell value: replaces all whitespace sequences (including newlines) with a single space, strips leading/trailing whitespace, and returns `""` for `None` values.

#### `extract_tables_from_pdf(pdf_bytes: bytes) -> List[List[List[str]]]`

Extracts every table from every page of the PDF. Returns a single flat list of all rows across all pages, in document order.

**Parameters:**
- `pdf_bytes` — Raw PDF file content.

**Returns:** A flat list of rows, where each row is a list of cleaned string cell values.

#### `identify_item_rows(all_rows, pattern) -> List[int]`

Scans every row and tests whether the first cell matches the item number regex. Whitespace and newlines are stripped from cell values before matching (handles cases like `"SC-\n01"`).

**Parameters:**
- `all_rows` — All extracted table rows.
- `pattern` — The regex pattern from `example_to_regex`.

**Returns:** A list of integer row indices identifying item data rows.

#### `detect_header_row(all_rows, first_item_idx) -> List[str]`

Searches backwards from the first data row to find a header. A valid header candidate must have at least 3 non-empty cells. Empty cells are replaced with generic names (`"Column 1"`, `"Column 2"`, etc.).

**Parameters:**
- `all_rows` — All extracted table rows.
- `first_item_idx` — Index of the first identified item row.

**Returns:** A list of header strings padded or truncated to match the column count of the data rows.

**Internal logic:** Searches up to 8 rows before the first item row. Falls back to auto-generated headers if no suitable row is found.

#### `build_dataframe(all_rows, item_indices, headers, pattern) -> pd.DataFrame`

Constructs a pandas DataFrame from the identified item rows. Each row is padded or truncated to match the header count. The first cell (item number) has all whitespace removed.

**Parameters:**
- `all_rows` — All extracted table rows.
- `item_indices` — Row indices that contain item data.
- `headers` — Column names for the DataFrame.
- `pattern` — The item number regex (used for reference).

**Returns:** A pandas DataFrame with one row per item.

---

### Module 3: Excel Export

Converts the final DataFrame into a formatted Excel file. Columns where more than 50% of non-empty values are numeric are written as actual numbers (not text strings), with appropriate formatting and right-alignment.

#### `try_parse_number(val) -> Union[int, float, str]`

Attempts to parse a cell value as a number. Strips commas (thousand separators) before parsing. Values with a decimal point become `float`; whole numbers become `int`; non-numeric values are returned unchanged.

**Examples:**

| Input | Output |
|---|---|
| `"202.00"` | `202.0` (float) |
| `"50"` | `50` (int) |
| `"5,000.00"` | `5000.0` (float) |
| `"PCS"` | `"PCS"` (unchanged) |

#### `is_numeric_column(series: pd.Series) -> bool`

Returns `True` if more than 50% of a column's non-empty values can be parsed as floats; otherwise `False`.

#### `build_excel(df, include_headers) -> bytes`

Creates a complete Excel workbook from the DataFrame using `openpyxl`.

**Parameters:**
- `df` — The final DataFrame to export.
- `include_headers` — Whether to write a styled header row (blue background, white text).

**Returns:** Raw `.xlsx` bytes ready for download.

**Formatting applied:**
- Numeric cells: right-aligned, appropriate number format (e.g. `"0.00"` for 2 decimal places)
- Text cells: left-aligned with word wrap
- All cells: thin grey borders
- Auto-sized column widths based on longest cell value

---

### Module 4: PDF Preview

#### `render_pdf_page_image(pdf_bytes, page_num=0) -> Optional[bytes]`

Renders a single PDF page as a PNG image at 150 DPI. Used in the merge cell editor so users can view the original PDF alongside the merge group controls. Returns `None` silently on failure.

**Parameters:**
- `pdf_bytes` — Raw PDF file content.
- `page_num` — Zero-indexed page number (default: `0`).

**Returns:** PNG image bytes, or `None` on failure.

---

### Module 5: Streamlit UI Helpers

#### `apply_css()`

Injects custom CSS into the Streamlit page. Imports DM Sans from Google Fonts and defines styles for the main header, subtitle, step headers (numbered circles), metric cards (gradient background), merge group cards (amber border), and the download button.

#### `step_header(n, title)`

Renders a styled step header with a numbered circle badge and bottom border. Used to mark each phase of the workflow (Steps 1–5).

**Parameters:**
- `n` — The step number.
- `title` — The step title text.

#### `metric_card(value, label) -> str`

Returns an HTML string for a metric display card showing a large bold number and a small label. Used in Step 1 to show extraction summary statistics.

**Parameters:**
- `value` — The number or text to display prominently.
- `label` — The descriptive label below the value.

**Returns:** An HTML string for use with `st.markdown(unsafe_allow_html=True)`.

---

### Module 6: Main Application Flow

The `main()` function (lines 330–622) is the entry point called by `streamlit run app.py`. It configures the page, renders the sidebar, and runs a 5-step workflow.

#### Step 1 — Sidebar Configuration
Renders three sidebar sections:
- **PDF uploader** — accepts `.pdf` files
- **Item number format** — user types an example (e.g. `"SC-01"`); the app generates the regex pattern and shows a confirmation badge
- **Export options** — toggle for including column headers

#### Step 2 — Extraction Results
Displays three metric cards: total items found, columns detected, and empty cells — giving an immediate overview of extraction quality.

#### Step 3 — Edit Column Names
Shows editable text inputs for each detected column name, arranged 3 per row. Renamed values are stored in `st.session_state.col_renames`. A uniqueness check appends suffixes to duplicate names.

#### Step 4 — Fix Merged Cells
The merge group editor. Users can:
- View the original PDF page for reference
- Add merge groups by selecting a From/To item range, choosing columns, and entering a shared value
- View and delete existing merge groups (displayed as amber cards)

Merge group state lives in `st.session_state.merge_groups`. After the editor, merge values are applied to all rows in each group's range.

#### Step 5 — Review and Edit Data
Displays the full DataFrame in Streamlit's `st.data_editor` — an interactive grid where users can click any cell to edit its value directly.

#### Step 6 — Select Columns and Download
A multiselect widget lets users choose which columns to include. `build_excel()` generates the `.xlsx` bytes and a download button provides the file labelled with the row and column count.

---

## Data Flow

```
PDF Upload     →  pdf_bytes
User Example   →  example_to_regex()       →  regex pattern
pdf_bytes      →  extract_tables_from_pdf() →  all_rows (flat list)
all_rows       →  identify_item_rows()      →  item_indices
all_rows       →  detect_header_row()       →  headers
all_rows + indices + headers
               →  build_dataframe()         →  DataFrame
DataFrame      →  column rename (UI)        →  renamed DataFrame
DataFrame      →  merge group fill          →  merged DataFrame
DataFrame      →  st.data_editor()          →  edited DataFrame
DataFrame      →  build_excel()             →  .xlsx bytes  →  download
```

---

## Session State Keys

Streamlit re-runs the entire script on every user interaction. These keys persist data across reruns:

| Key | Type | Purpose |
|---|---|---|
| `col_renames` | `dict` | Maps original column names to user-edited names |
| `merge_groups` | `list` of `dict` | Each dict contains: `from`, `to`, `start_idx`, `end_idx`, `columns`, `values` |
| `editor` | DataFrame | The `data_editor` widget's internal state (auto-managed by Streamlit) |
