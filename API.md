# `CustomListBox` — API Reference

Back to **[Overview & Developer Guide (`README.md`)](README.md)**.

This document covers every public enumeration, method, property, and event exposed by [`src/CustomListBox.cls`](src/CustomListBox.cls).

---

## Contents

1. [Conventions (`0`-Based Indexing & `ViewRow` vs. `SourceRow`)](#1-conventions)
2. [Enumerations](#2-enumerations)
3. [Initialization, Focus & Batch Updates](#3-initialization-focus--batch-updates)
4. [Loading Data & Accessing Rows](#4-loading-data--accessing-rows)
5. [Columns, Headers, AutoFit & Freeze Panes](#5-columns-headers-autofit--freeze-panes)
6. [Sorting & Filtering](#6-sorting--filtering)
7. [Selection, Bound Values, Clipboard, Undo/Redo & Export](#7-selection-bound-values-clipboard-undoredo--export)
8. [Toolbar, Summaries, Context Menus, Layout Persistence & Styling](#8-toolbar-summaries-context-menus-layout-persistence--styling)
9. [Events](#9-events)

---

## 1. Conventions

- **Consistent `0`-Based `Long` Indices**: All row indices, column indices, `BoundColumn`, and `TextColumn` are **`0`-based** (`0 To Count - 1`) and typed as `Long` (supporting well over `32,767` rows).
  - *Note for `MSForms.ListBox` users:* Standard `MSForms.ListBox` uses `0`-based `.List(row, col)` and `.ListIndex`, but `1`-based `.BoundColumn` / `.TextColumn`. In `CustomListBox`, **`BoundColumn` and `TextColumn` are also `0`-based** (`0` = first column, `-1` = `ListIndex` for `BoundColumn` or first visible column for `TextColumn`) so you never have to mix index bases.
- **`ViewRow` vs. `SourceRow`**:
  - **`ViewRow` (`0 To ListCount - 1`)** refers to the row's current visual position after sorting and filtering.
  - **`SourceRow` (`0 To TotalRowCount - 1`)** refers to the row's permanent index in the loaded dataset, unaffected by sorting or filtering.
- **Predeclared Class (`Attribute VB_PredeclaredId = True`)**: You can call `CustomListBox.Init(...)` and `CustomListBox.Create(...)` directly as factory methods without `New CustomListBox`.

---

## 2. Enumerations

### `lbColumnType`
Controls how cells in a column are rendered.

| Member | Value | Description |
| :--- | :---: | :--- |
| `lbColText` | `0` | *(Default)* Formatted text, number, currency, percentage, or date using `.ColumnFormat(Col)`. |
| `lbColCheckBox` | `1` | Centered modern checkbox (`✔`). Interactive on click / `Space` when `Editable = True`. |
| `lbColColorSwatch` | `2` | Centered color rectangle filling the cell (expects a `Long` RGB value). |
| `lbColColorBadge` | `3` | Small color square next to text. Accepts `"RGB\|Text"` (e.g. `"1096080\|Engineering"`) or plain text paired with `SetCellStyle(..., SwatchColor:=...)`. |
| `lbColDataBar` | `4` | Proportional horizontal bar drawn behind the numeric text, scaled automatically between the column's minimum and maximum values. |

### `lbSortDirection`
Controls column sort direction.

| Member | Value | Description |
| :--- | :---: | :--- |
| `lbSortNone` | `0` | Unsorted / removes column from active sort rules. |
| `lbSortAscending` | `1` | Ascending order (`▲`). |
| `lbSortDescending` | `-1` | Descending order (`▼`). |

### `lbGridLines`
Bitmask flags controlling horizontal and vertical cell borders.

| Member | Value | Description |
| :--- | :---: | :--- |
| `lbGridNone` | `0` | No gridlines between cells. |
| `lbGridHorizontal` | `1` | *(Default)* Horizontal row dividers only. |
| `lbGridVertical` | `2` | Vertical column dividers only. |
| `lbGridBoth` | `3` | Both horizontal and vertical gridlines. |

### `lbToolbarItems`
Bitmask flags controlling which items appear in the built-in top toolbar when `.ShowToolbar = True`. Combine any subset with `Or` (for example, `lbToolSearch Or lbToolFilter`).

| Member | Value | Description |
| :--- | :---: | :--- |
| `lbToolNone` | `0` | Hides all toolbar items. |
| `lbToolSearch` | `1` | Global live search box (`Ctrl+F`) with clear (`✕`) button. |
| `lbToolFilter` | `2` | `Filter` toggle button showing/hiding header filter buttons (`Shift+Click` clears all active filters). |
| `lbToolFreeze` | `4` | Excel-style `Freeze Left` / `Unfreeze (N)` button based on columns to the left of the active cell. |
| `lbToolAutoFit` | `8` | `AutoFit` button that sizes all visible columns to fit content. |
| `lbToolGridLines` | `16` | `Grid` button cycling `All` -> `H` -> `V` -> `Off`. |
| `lbToolZebra` | `32` | `Zebra` toggle button enabling or disabling alternating odd-row shading. |
| `lbToolSummary` | `64` | `Totals` toggle button showing or hiding the pinned Total Row (auto-shown only when at least one column summary is configured or `ShowSummaryRow = True`). |
| `lbToolAll` | `127` | *(Default)* Enables all seven toolbar items. |

### `lbSummaryType`
Controls per-column aggregate calculations in the lazy pinned summary/totals row (see `SetColumnSummary` and `ShowSummaryRow`).

| Member | Value | Description |
| :--- | :---: | :--- |
| `lbSumNone` | `0` | *(Default)* No summary displayed for this column. |
| `lbSumSum` | `1` | Sum of numeric values across currently visible (`SUBTOTAL`-style filtered) rows. |
| `lbSumAverage` | `2` | Arithmetic mean of numeric values across visible rows (`"-"` when none). |
| `lbSumCount` | `3` | Count of non-blank cells across visible rows (or count of checked `True` rows on `lbColCheckBox` columns). |
| `lbSumCountNumbers` | `4` | Count of numeric values across visible rows. |
| `lbSumMin` | `5` | Minimum numeric value across visible rows (`"-"` when none). |
| `lbSumMax` | `6` | Maximum numeric value across visible rows (`"-"` when none). |
| `lbSumCustom` | `7` | Static caption text supplied via `CustomText` (for example `"Total"`). |

---

## 3. Initialization, Focus & Batch Updates

| Member | Signature & Description |
| :--- | :--- |
| **`Init`** | `CustomListBox.Init(ByVal HostFrame As MSForms.Frame) As CustomListBox`<br>Attaches a new `CustomListBox` instance to an existing `MSForms.Frame` on your UserForm and builds the internal grid chrome. Each instance uses a unique internal control-name prefix, so multiple `CustomListBox` instances can coexist on the same UserForm. |
| **`Create`** | `CustomListBox.Create(ByVal Container As Object, ByVal LeftPt As Single, ByVal TopPt As Single, ByVal WidthPt As Single, ByVal HeightPt As Single) As CustomListBox`<br>Creates a new host `MSForms.Frame` inside `Container` (a `UserForm`, `Frame`, or `Page`) at the specified coordinates (in points) and initializes `CustomListBox` on it. |
| **`BeginUpdate`** / **`EndUpdate`** | `Sub BeginUpdate()` / `Sub EndUpdate()`<br>Suspends intermediate projection, layout, and viewport repaints while you configure multiple properties or load data. Supports nested calls; refreshes once when the outer `EndUpdate` finishes. |
| **`Refresh`** | `Sub Refresh()`<br>Forces a full projection rebuild, layout recalculation, and viewport repaint. |
| **`OnHostExit`** | `Sub OnHostExit(Optional ByVal CommitChanges As Boolean = True)`<br>Commits (or cancels) any active cell edit, closes any open filter dropdown, column chooser, picklist popup, or context menu, removes the blue focus ring from the search box, and clears hover/drag states. Call this from `Frame1_Exit` (and optionally `UserForm_MouseDown`). |
| **`SetFocus`** | `Sub SetFocus()`<br>Moves keyboard focus into the grid so arrow keys, `Space`, `F2`, `Ctrl+A`, `Ctrl+C`, and `Ctrl+F` respond immediately. |
| **`FocusSearch`** | `Sub FocusSearch()`<br>Focuses and selects the text in the built-in toolbar's global search box (if visible). |
| **`IsEditing`** | `Property Get IsEditing() As Boolean`<br>Returns `True` while an inline cell editor is open. |
| **`ExitEditMode`** | `Sub ExitEditMode(Optional ByVal CommitChanges As Boolean = True)`<br>Closes an open inline cell editor, either saving (`True`) or discarding (`False`) the user's typed text. |
| **`HostFrame`** / **`BodyFrame`** / **`FrozenBodyFrame`** | Read-only `MSForms.Frame` references to the outer container, scrollable right body pane, and frozen left body pane. |

---

## 4. Loading Data & Accessing Rows

| Member | Signature & Description |
| :--- | :--- |
| **`LoadArray`** | `Sub LoadArray(ByRef Data As Variant, Optional ByVal HasHeaders As Boolean = False)`<br>Loads any 1D or 2D array (with any lower bound, such as `0`-based or `1`-based). Preserves existing column definitions and expands `ColumnCount` automatically if the array has more columns. When `HasHeaders = True`, the first row of `Data` sets column headers. |
| **`BindRange`** | `Sub BindRange(ByVal SourceRange As Object, Optional ByVal HasHeaders As Boolean = True, Optional ByVal CopyFormats As Boolean = True)`<br>Late-bound loader for an `Excel.Range`. Preserves `Date`, `Currency`, and worksheet error (`#N/A`, `#DIV/0!`, etc.) values, and optionally copies Excel column widths (keeping hidden worksheet columns hidden), number formats, and horizontal alignments. |
| **`BindListObject`** | `Sub BindListObject(ByVal TableObject As Object, Optional ByVal CopyFormats As Boolean = True)`<br>Late-bound loader for an `Excel.ListObject` (Excel structured table), reading its headers and `DataBodyRange` (cleanly loading `0` rows when empty and excluding any Totals Row). |
| **`List`** | `Property Get / Let List([pvargRow], [pvargCol]) As Variant`<br>• With no arguments: reads the current sorted/filtered 2D `Variant` array (`0 To ListCount - 1, 0 To ColumnCount - 1`), or loads a 1D/2D array when assigned.<br>• With `(ViewRow, Col)`: reads or writes a single cell at the given visible row (`Col` defaults to `0`). |
| **`SourceList`** | `Property Get / Let SourceList(ByVal SourceRow As Long, ByVal Col As Long) As Variant`<br>Reads or writes a cell directly by its permanent `SourceRow` index, regardless of current sort or filter state. |
| **`AddItem`** | `Sub AddItem(Optional ByVal ItemOrRowArray As Variant, Optional ByVal InsertSourceIndex As Long = -1)`<br>Appends (or inserts at `InsertSourceIndex`) a new row. Pass a single value for column `0`, a 1D `Array(...)`, or a single-row/column 2D array (such as a `1xN` `Range.Value` slice). |
| **`RemoveItem`** | `Sub RemoveItem(ByVal ViewRow As Long)`<br>Deletes the record currently shown at `ViewRow`, updating selections and cell/row style indices automatically. |
| **`Clear`** | `Sub Clear(Optional ByVal KeepColumns As Boolean = True)`<br>Removes all rows and styles. Pass `KeepColumns := False` to also reset columns, sort rules, and filters back to a single default column. |
| **`ListCount`** | `Property Get ListCount() As Long`<br>Number of rows currently visible after filtering. |
| **`TotalRowCount`** | `Property Get TotalRowCount() As Long`<br>Total number of rows stored in the dataset before filtering. |
| **`ViewToSourceRow`** | `Function ViewToSourceRow(ByVal ViewRow As Long) As Long`<br>Maps a visible `ViewRow` (`0 To ListCount - 1`) to its underlying `SourceRow` (returns `-1` if out of range). |
| **`SourceToViewRow`** | `Function SourceToViewRow(ByVal SourceRow As Long) As Long`<br>Finds the current `ViewRow` for a given `SourceRow` (returns `-1` if hidden by an active filter). |
| **`ToArray`** | `Function ToArray(Optional ByVal VisibleOnly As Boolean = True, Optional ByVal IncludeHeaders As Boolean = False, Optional ByVal VisibleColumnsOnly As Boolean = False, Optional ByVal FormattedText As Boolean = False, Optional ByVal OneBased As Boolean = False) As Variant`<br>Exports the current filtered/sorted view (or full source dataset when `VisibleOnly := False`) as a 2D `Variant` array (`0`-based by default, or `1`-based when `OneBased := True` for direct Excel worksheet assignment). Returns `Empty` when the exported row or column count is `0`. |
| **`ToRange`** | `Sub ToRange(ByVal TargetRange As Object, Optional ByVal VisibleOnly As Boolean = True, Optional ByVal IncludeHeaders As Boolean = True, Optional ByVal VisibleColumnsOnly As Boolean = True, Optional ByVal FormattedText As Boolean = False, Optional ByVal ApplyFormats As Boolean = True)`<br>Writes the exported grid view to `TargetRange` (resizing from `TargetRange.Cells(1, 1)`) in a single bulk `.Value` write, stripping `"RGB\|"` prefixes on `lbColColorBadge` cells, guarding formula-prefix strings, bolding headers, and optionally applying `.ColumnFormat` patterns. |

---

## 5. Columns, Headers, AutoFit & Freeze Panes

| Member | Signature & Description |
| :--- | :--- |
| **`ConfigureColumn`** | `Sub ConfigureColumn(ByVal Col As Long, [Header], [Width As Single = -1!], [Align As fmTextAlign = fmTextAlignLeft], [NumberFormat As String = ""], [ColType As lbColumnType = lbColText], [Editable As Boolean = False], [Sortable As Boolean = True], [DataBarColor As Long = -1], [FlexWeight As Single = -1!])`<br>All-in-one helper to configure column `Col`. Automatically grows `ColumnCount` if `Col >= ColumnCount`. Passing `Width := 0` hides the column; leaving `Width := -1` keeps its current width; passing `FlexWeight > 0` enables proportional fill sizing. |
| **`SetHeaders`** | `Sub SetHeaders(ParamArray Headers() As Variant)`<br>Sets column captions from a comma-separated argument list (`.SetHeaders "ID", "Name", "Role"`), a 1D array, or a single-row/column 2D array. |
| **`ColumnCount`** | `Property Get / Let ColumnCount() As Long` *(Default: `1`)*<br>Gets or sets the number of columns in the grid. |
| **`ColumnWidths`** | `Property Get / Let ColumnWidths() As String`<br>Semicolon- or comma-separated column widths in points or proportional star weights (e.g. `"50; 130; 2*; 1*; 90"` or `"60, *, 80"`). Setting `"0"` hides that column; `"*"` / `"fill"` / `"2*"` distributes remaining inner frame width proportionally (accounting for any vertical scrollbar); assigning `""` distributes widths evenly via `AutoWidths`. |
| **`ColumnFlexWeight(Col)`** | `Single` *(Default: `0`)* — Proportional star-sizing weight (`0` = fixed width; `> 0` = expands/shrinks proportionally when the grid resizes; automatically resets to `0` if the column is manually resized or auto-fitted). |
| **`AutoWidths`** | `Sub AutoWidths()`<br>Divides the available inner width evenly across all visible columns. |
| **`AutoFitColumns`** | `Sub AutoFitColumns(Optional ByVal Col As Long = -1, Optional ByVal IncludeHeader As Boolean = True, Optional ByVal MaxWidth As Single = 420!)`<br>Sizes one column (`Col >= 0`) or all visible columns (`Col = -1`) to fit their longest visible values and header text, capped at `MaxWidth` points. |
| **`ColumnHeader(Col)`** | `String` — Header caption for column `Col`. |
| **`ColumnWidth(Col)`** | `Single` — Width in points (`<= 0` hides the column; `> 0` makes it visible). |
| **`ColumnAlign(Col)`** | `MSForms.fmTextAlign` — `fmTextAlignLeft`, `fmTextAlignCenter`, or `fmTextAlignRight`. |
| **`ColumnFormat(Col)`** | `String` — VBA `Format$` pattern applied when displaying values (e.g. `"$#,##0"`, `"0.0%"`, `"yyyy-mm-dd"`). |
| **`ColumnType(Col)`** | `lbColumnType` — Visual renderer for column `Col` (`lbColText`, `lbColCheckBox`, `lbColColorSwatch`, `lbColColorBadge`, `lbColDataBar`). |
| **`ColumnVisible(Col)`** | `Boolean` — Shows or hides column `Col` without deleting its data. |
| **`ColumnEditable(Col)`** | `Boolean` — Enables inline text/picklist editing (`F2` / double-click), interactive checkbox toggling (`Space` / click), or inline color picking (`Pick Color...` on `lbColColorBadge` / `lbColColorSwatch`, plus `F2` / double-click on `lbColColorSwatch`) when `.Locked = False`. |
| **`SetColumnPickList`** | `Sub SetColumnPickList(ByVal Col As Long, ByVal Items As Variant, Optional ByVal StrictMatch As Boolean = False)`<br>Attaches a searchable dropdown picklist to column `Col` (accepting a `1D`/`2D` array, `Collection`, or `;`/`\|`/`,`-delimited string) and enables `Editable = True`. Opening the cell editor (`F2`, double-click, `Alt+Down`, or direct typing) shows a live-filtered popup list below/above the cell. When `StrictMatch = True`, edits and pastes not matching an item in `Items` are rejected. |
| **`ClearColumnPickList`** / **`HasColumnPickList`** | `Sub ClearColumnPickList(ByVal Col As Long)` / `Function HasColumnPickList(ByVal Col As Long) As Boolean`<br>Removes or queries whether a picklist is configured on column `Col`. |
| **`OpenColumnChooser`** | `Sub OpenColumnChooser()`<br>Opens an interactive searchable checklist popup allowing the user to show or hide columns at runtime (always preserving at least one visible column). |
| **`ColumnSortable(Col)`** | `Boolean` — Allows or prevents sorting when the user clicks column `Col`'s header. |
| **`ShowHeaders`** | `Boolean` *(Default: `True`)* — Shows or hides the column header band. |
| **`ShowRowSelector`** | `Boolean` *(Default: `True`)* — Shows or hides the pinned left row-selector gutter and top-left Select-All corner button (`◢`). |
| **`AllowColumnResize`** | `Boolean` *(Default: `True`)* — Allows users to drag or double-click header dividers to resize/auto-fit columns. |
| **`FrozenColumns`** | `Long` *(Default: `0`)* — Locks the first `N` columns on the left so they remain pinned while remaining columns scroll horizontally. |
| **`FreezeLineColor`** | `Long` *(Default: `RGB(148, 163, 184)`)* — Color of the vertical divider separating frozen and scrollable columns. |

---

## 6. Sorting & Filtering

| Member | Signature & Description |
| :--- | :--- |
| **`SortBy`** | `Sub SortBy(ByVal Col As Long, Optional ByVal Direction As lbSortDirection = lbSortAscending, Optional ByVal AppendMultiSort As Boolean = False)`<br>Sorts the grid by column `Col` using a type-aware stable MergeSort (sorting `lbColColorBadge` columns by label text and keeping blank cells at the bottom in both ascending and descending order). Pass `AppendMultiSort := True` to add or update a secondary/tertiary sort level, or `Direction := lbSortNone` to remove sorting. |
| **`ClearSort`** | `Sub ClearSort()`<br>Removes all active sort rules and restores source row order. |
| **`GetColumnSortDirection`** | `Function GetColumnSortDirection(ByVal Col As Long) As lbSortDirection`<br>Returns `lbSortAscending`, `lbSortDescending`, or `lbSortNone` for column `Col`. |
| **`ShowFilters`** | `Boolean` *(Default: `True`)* — Shows or hides the Excel-style filter dropdown buttons (`▼`) on the right side of each column header (`.ShowFilterRow` is kept as a backward-compatible alias). Turning `ShowFilters` off also clears active column filters so rows are not left hidden. |
| **`ColumnFilter(Col)`** | `Property Get / Let ColumnFilter(ByVal Col As Long) As String`<br>• **Get**: Returns the active filter summary for column `Col` (e.g. `">= 80000 And <= 120000"`, `"(3 selected)"`, or programmatic expression).<br>• **Let**: Applies a filter expression from VBA (`>=`, `<=`, `<>`, `>`, `<`, `=`, `*` / `?` wildcards, or case-insensitive substring) and syncs matching rules into the column's Custom Filter dropdown tab. Assigning `""` clears that column's filter. |
| **`FilterByValue`** | `Sub FilterByValue(ByVal Col As Long, ByVal Value As Variant, Optional ByVal Exclude As Boolean = False)`<br>Filters column `Col` to rows matching `Value`'s formatted display text (`Exclude := False`), or cumulatively excludes `Value` from the currently visible rows (`Exclude := True`), synchronizing with the column's Values checklist dropdown. |
| **`GlobalFilter`** | `String` *(Default: `""`)* — Case-insensitive search query matched across all visible text/numeric/date columns (kept synchronized with the toolbar search box). |
| **`ClearFilters`** | `Sub ClearFilters()`<br>Clears `GlobalFilter` and all per-column value sets, custom operator filters, and filter expressions at once. |

---

## 7. Selection, Bound Values, Clipboard, Undo/Redo & Export

| Member | Signature & Description |
| :--- | :--- |
| **`MultiSelect`** | `MSForms.fmMultiSelect` *(Default: `fmMultiSelectExtended`)* — `fmMultiSelectExtended` (contiguous 2D cell ranges + Shift/Ctrl row selection in the left gutter), `fmMultiSelectMulti` (contiguous 2D cell ranges + click-to-toggle rows in the left gutter), or `fmMultiSelectSingle` (1x1 cell / single-row selection). |
| **`HasCellSelection`** | `Property Get HasCellSelection() As Boolean` — Returns `True` when a contiguous 2D cell rectangle is active (as opposed to full-row gutter selection). |
| **`SelStartRow`** / **`SelEndRow`** | `Property Get` (`Long`) — Normalized `0`-based top and bottom `ViewRow` bounds of the active 2D cell selection (`-1` when none). |
| **`SelStartCol`** / **`SelEndCol`** | `Property Get` (`Long`) — Normalized `0`-based left and right `Col` bounds of the active 2D cell selection (`-1` when none). |
| **`SelectRange`** | `Sub SelectRange(ByVal StartViewRow As Long, ByVal StartCol As Long, Optional ByVal EndViewRow As Long = -1, Optional ByVal EndCol As Long = -1)`<br>Programmatically selects a contiguous 2D cell rectangle with `(StartViewRow, StartCol)` as the active anchor cell. |
| **`ListIndex`** | `Long` *(Default: `-1`)* — Gets the active `ViewRow`, or selects that full row (`-1` clears active row) and scrolls it into view. |
| **`ActiveColumn`** | `Long` *(Default: `0`)* — Gets or sets the active anchor column index (used for cell focus, direct typing / `F2` editing, `Left`/`Right` navigation, and Excel-style `Freeze Left`). |
| **`Selected(ViewRow)`** | `Boolean` — Gets or sets full-row selection state for `ViewRow`. |
| **`SelectionCount`** | `Property Get SelectionCount() As Long` — Count of currently visible full-row selections. |
| **`HasSelections`** | `Property Get HasSelections() As Boolean` — Fast check returning `True` when at least one visible full row is selected. |
| **`SelectedRows`** | `Function SelectedRows() As Long()` — Returns a `0`-based array of selected full-row `ViewRow` indices (unallocated when `SelectionCount = 0`; check `HasSelections` first). |
| **`SelectedSourceRows`** | `Function SelectedSourceRows() As Long()` — Returns a `0`-based array of selected full-row `SourceRow` indices across the entire dataset. |
| **`SelectedValues`** | `Function SelectedValues(Optional ByVal Col As Long = -2) As Variant()` — Returns an array of values from column `Col` (defaults to `BoundColumn`) for all selected visible rows, or an array of `ViewRow` indices when `Col = -1`. |
| **`SelectAll`** / **`SelectNone`** | Selects all visible full rows or clears both cell-range and row selections. |
| **`EnsureVisible`** | `Sub EnsureVisible(ByVal ViewRow As Long, Optional ByVal Col As Long = -1)`<br>Scrolls the viewport minimally so `ViewRow` (and optionally non-frozen column `Col`) is completely visible. |
| **`BoundColumn`** | `Long` *(Default: `0`)* — `0`-based column returned by `.Value` (`-1` makes `.Value` return `.ListIndex`). |
| **`TextColumn`** | `Long` *(Default: `-1`)* — `0`-based column formatted and returned by `.Text` (`-1` uses the first visible column). |
| **`Value`** | `Variant` — Gets or sets the bound value for the active row (`Null` when no row is active). Assigning `.Value = someId` finds and selects the matching visible row. |
| **`Text`** | `Property Get Text() As String` — Formatted display string of the active row's `TextColumn` (extracts the clean label text on `lbColColorBadge` columns). |
| **`GetSelectionTSV`** | `Function GetSelectionTSV(Optional ByVal IncludeHeaders As Boolean = True) As String`<br>Builds a tab-separated (`vbTab` / `vbCrLf`) string of the active 2D cell selection (across visible non-zero-width columns) or of all selected full rows, exporting formatted display text (and clean badge labels on `lbColColorBadge` columns) with RFC-4180 quoting when values contain tabs, line breaks, or quotes. |
| **`CopySelectionToClipboard`** | `Sub CopySelectionToClipboard(Optional ByVal IncludeHeaders As Boolean = True)`<br>Copies `GetSelectionTSV` directly to the system clipboard (`Ctrl+C` omits headers when copying a 2D cell range and includes headers when copying full rows). |
| **`PasteFromClipboard`** / **`PasteTSV`** | `Function PasteFromClipboard() As Long` / `Function PasteTSV(ByVal TsvText As String) As Long`<br>Parses tab/newline-delimited text (including RFC-4180 multi-line quoted cells) and pastes across visible editable columns starting at the active cell (`Ctrl+V` / `Shift+Insert`), or fills the entire selected range when pasting a single value. Applies type/picklist coercion, fires `CellValueChanged` per cell, records a single undo batch, and returns the number of modified cells. |
| **`Undo`** / **`Redo`** | `Function Undo() As Boolean` / `Function Redo() As Boolean`<br>Reverts (`Ctrl+Z`) or reapplies (`Ctrl+Y` / `Ctrl+Shift+Z`) the most recent cell-edit batch (up to `32` batches), firing `CellValueChanged` and rebuilding sort/filter projections when needed. |
| **`CanUndo`** / **`CanRedo`** / **`ClearUndo`** | `Property Get CanUndo() As Boolean` / `Property Get CanRedo() As Boolean` / `Sub ClearUndo()`<br>Queries or clears the bounded cell-edit undo/redo ring buffer (automatically cleared on structural changes like `LoadArray`, `AddItem`, `RemoveItem`, or `Clear`). |

---

## 8. Toolbar, Summaries, Context Menus, Layout Persistence & Styling

### Toolbar, Pinned Summary Row, Context Menus, Layout & Footer

| Member | Default | Description |
| :--- | :---: | :--- |
| **`ShowToolbar`** | `True` | Shows or hides the built-in top search & command toolbar. |
| **`ToolbarItems`** | `lbToolAll` | Bitmask of `lbToolbarItems` flags choosing which controls appear in the toolbar. |
| **`ShowFooter`** | `False` | Shows or hides the bottom status bar (`"Showing X of Y rows"`, `"N cells (RxC)"` or `"Z rows selected"`, and active `Frozen` / `Sorted` / `Filtered` indicators alongside live Excel-style **`Avg \| Count \| Sum`** whenever a multi-cell range is selected, compacting automatically on narrow widths). |
| **`ShowSummaryRow`** | `False` | Shows or hides the lazy pinned `SUBTOTAL`-style summary row above the footer (automatically set to `True` when `SetColumnSummary` configures an aggregate; toggleable visually via the auto-shown `Totals` toolbar pill or the header context menu's *Hide/Show Total Row*; allocates `0` controls at `Init` when unused). |
| **`SetColumnSummary`** | — | `Sub SetColumnSummary(ByVal Col As Long, ByVal SummaryType As lbSummaryType, Optional ByVal CustomText As String = "")`<br>Configures an aggregate (`lbSumSum`, `lbSumAverage`, `lbSumCount`, `lbSumCountNumbers`, `lbSumMin`, `lbSumMax`, or `lbSumCustom`) on column `Col`, optionally prefixed by `CustomText`. |
| **`GetColumnSummary`** / **`GetColumnSummaryValue`** | `lbSumNone` | `Function GetColumnSummary(Col) As lbSummaryType` / `Function GetColumnSummaryValue(Col) As Variant`<br>Reads the configured `lbSummaryType` or computes the current raw aggregate value over visible rows. |
| **`ClearSummaries`** | — | `Sub ClearSummaries()` — Clears all column summaries and hides the summary row. |
| **`EnableContextMenu`** | `True` | Enables or disables lazy right-click context menus on column headers and data cells (plus `Shift+F10` / `Menu` key). Cell menus offer *Copy*, *Copy with Headers*, *Paste*, **Pick Color...** (24 square swatches + `#RRGGBB` / `R,G,B` on editable badge/swatch columns), *Undo*, *Filter to Value*, *Exclude Value*, *Clear Filter* / *Clear All Filters*, and *Freeze to Left* / *Unfreeze Panes*; header menus offer *Sort Asc/Desc*, *Clear Sort*, *Clear Filter* / *Clear All Filters*, *Freeze to Left* / *Unfreeze Panes*, *AutoFit*, *Hide/Show All Columns*, *Column Chooser...*, and *Hide/Show Total Row* (when summaries exist). |
| **`AddContextMenuItem`** | — | `Sub AddContextMenuItem(ByVal ActionKey As String, ByVal Caption As String, Optional ByVal BeginGroup As Boolean = False, Optional ByVal ShortcutText As String = "")`<br>Appends a custom action item when called inside a `BeforeContextMenu` event handler; clicking it fires `ContextMenuClick`. |
| **`SaveLayout`** / **`LoadLayout`** | — | `Function SaveLayout([IncludeFilters = True], [IncludeSort = True]) As String`<br>`Function LoadLayout(ByVal LayoutState As String, [ApplyFilters = True], [ApplySort = True]) As Boolean`<br>Serializes and restores user layout preferences (`CLB1\|...` token string: column widths, flex weights, visibility, frozen columns, gridlines, zebra/toolbar/header/footer/summary toggles, sort rules, summaries, and active filters) in one batched pass. |
| **`EmptyText`** | `"No items to display"` | Centered message shown when `ListCount = 0`. |

### Typography, Geometry & Host Frame

| Member | Default | Description |
| :--- | :---: | :--- |
| **`Font`** / **`SetFont`** | `"Segoe UI"`, `9pt` | Access `.Font` (`stdole.StdFont` on Windows) or call `.SetFont([FontName], [FontSize], [Bold], [Italic])`. Automatically recalculates row, header, toolbar, and footer heights. |
| **`RowHeight`** | Auto (~`18pt`) | Row height in points. Assign `<= 0` to re-enable automatic sizing based on font + padding. |
| **`HeaderHeight`** | `21pt` | Column header band height in points (minimum `12pt`). |
| **`SetPadding`** | `4.5, 2.25, 4.5, 2.25` | `Sub SetPadding([LeftPt], [TopPt], [RightPt], [BottomPt])` — Sets inner cell padding in points. |
| **`Move`** | — | `Sub Move(LeftPt, TopPt, [WidthPt], [HeightPt])` — Moves/resizes the host frame and triggers relayout if size changed. |
| **`Left`**, **`Top`**, **`Width`**, **`Height`** | Host frame | Reads or updates the host frame's bounds (snapped to device pixels). |
| **`Enabled`** / **`Locked`** / **`Visible`** | `True` / `False` / `True` | `Enabled = False` disables all interaction; `Locked = True` allows scrolling, sorting, filtering, and copying while preventing selection changes and cell edits. |
| **`BorderStyle`**, **`BorderColor`**, **`SpecialEffect`**, **`Tag`** | Host frame / `""` | Pass-through styling properties for the outer host frame plus a general-purpose `.Tag` string. |

### Theme Colors & Declarative Row/Cell Styles

| Member | Default | Description |
| :--- | :---: | :--- |
| **`GridLines`** | `lbGridHorizontal` | `lbGridNone`, `lbGridHorizontal`, `lbGridVertical`, or `lbGridBoth`. |
| **`GridLineColor`** | `RGB(226, 232, 240)` | Color of horizontal/vertical gridlines and subtle borders. |
| **`BackColor`** | `RGB(255, 255, 255)` | Main grid background color. |
| **`AlternateRowColor`** | `RGB(248, 250, 252)` | Zebra-striping color on odd visible rows. Assign `-1` to disable alternating row shading. |
| **`ForeColor`** | `RGB(30, 41, 59)` | Default cell text color. |
| **`HeaderBackColor`** / **`HeaderForeColor`** | `RGB(241, 245, 249)` / `RGB(51, 65, 85)` | Column header background and text colors. |
| **`SelectionColor`** / **`SelectionForeColor`** | `RGB(37, 99, 235)` / `RGB(255, 255, 255)` | Highlight fill and text color for selected rows, active outlines, checked checkboxes, and filtered header buttons. |
| **`HoverColor`** | `RGB(239, 246, 255)` | Subtle row highlight under the mouse pointer. Assign `-1` to disable hover highlighting. |
| **`SetRowStyle`** | — | `Sub SetRowStyle(SourceRow, [BackColor], [ForeColor], [Bold], [Italic])`<br>Attaches persistent formatting to `SourceRow`. Omit an argument to leave it unchanged, or pass `Null` / `Empty` to clear just that override. |
| **`SetCellStyle`** | — | `Sub SetCellStyle(SourceRow, Col, [BackColor], [ForeColor], [Bold], [Italic], [SwatchColor])`<br>Attaches persistent `O(1)` per-row linked formatting to a specific cell (takes precedence over `SetRowStyle`). Pass `Null` / `Empty` to clear a specific attribute. |
| **`ClearStyles`** | — | `Sub ClearStyles()` — Clears all `SetRowStyle` and `SetCellStyle` overrides. |

---

## 9. Events

Declare your variable with `Private WithEvents m_grid As CustomListBox` to handle any of the following events:

| Event | Signature & When It Fires |
| :--- | :--- |
| **`Click`** | `Event Click()`<br>Fires when the user left-clicks a data row in the grid body. |
| **`Change`** | `Event Change()`<br>Fires whenever the cell or row selection changes (via mouse, keyboard, `.SelectRange`, `.ListIndex`, `.Selected`, `.SelectAll`, `.SelectNone`, or `.RemoveItem`) or when `.List(r, c)` modifies the currently bound `.Value`. |
| **`CellClick`** | `Event CellClick(ByVal ViewRow As Long, ByVal Col As Long, ByVal Button As Integer, ByVal Shift As Integer)`<br>Fires on mouse-down over any visible data cell, providing the `0`-based `ViewRow`, `Col`, mouse `Button`, and `Shift` modifier mask. |
| **`CellDblClick`** | `Event CellDblClick(ByVal ViewRow As Long, ByVal Col As Long, ByRef CancelEdit As Boolean)`<br>Fires when a user double-clicks a data cell. Set `CancelEdit = True` to prevent inline editing from opening on editable columns (for example, if double-clicking opens a detail form instead). |
| **`CellValueChanged`** | `Event CellValueChanged(ByVal SourceRow As Long, ByVal Col As Long, ByVal OldValue As Variant, ByRef NewValue As Variant, ByRef Cancel As Boolean)`<br>Fires per modified cell before an inline edit, `Ctrl+Enter` multi-cell fill, `Ctrl+V` clipboard paste, `Undo` / `Redo`, `Delete` clear, or interactive checkbox toggle is saved. You can inspect or transform `NewValue` in place, or set `Cancel = True` to reject that cell's change and keep `OldValue`. |
| **`HeaderClick`** | `Event HeaderClick(ByVal Col As Long, ByVal Shift As Integer, ByRef CancelSort As Boolean)`<br>Fires when a column header is clicked. Set `CancelSort = True` to suppress automatic sorting and run custom logic instead. |
| **`BeforeContextMenu`** | `Event BeforeContextMenu(ByVal IsHeader As Boolean, ByVal ViewRow As Long, ByVal Col As Long, ByRef Cancel As Boolean)`<br>Fires right before a header (`IsHeader = True`, `ViewRow = -1`) or cell (`IsHeader = False`) right-click context menu opens. Call `.AddContextMenuItem` here to append custom app commands, or set `Cancel = True` to suppress the menu. |
| **`ContextMenuClick`** | `Event ContextMenuClick(ByVal ActionKey As String, ByVal ViewRow As Long, ByVal Col As Long)`<br>Fires when the user selects a custom item added via `AddContextMenuItem`. |
| **`FormatCell`** | `Event FormatCell(ByVal SourceRow As Long, ByVal Col As Long, ByVal Value As Variant, ByRef BackColor As Long, ByRef ForeColor As Long, ByRef Bold As Boolean)`<br>Fires during viewport rendering for each visible cell. Modify `BackColor`, `ForeColor`, or `Bold` for lightweight, zero-storage conditional formatting. |
| **`FilterChanged`** | `Event FilterChanged(ByVal VisibleCount As Long, ByVal TotalCount As Long)`<br>Fires whenever global search, filter dropdown selections, custom operator filters, `.ColumnFilter`, `.ClearFilters`, or cell edits under an active filter change the visible row count. |
| **`KeyDown`** / **`KeyUp`** | `Event KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)`<br>`Event KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)`<br>Fires when keys are pressed while the grid has focus. Set `KeyCode.Value = 0` in `KeyDown` to consume a keystroke before default grid navigation runs. |
