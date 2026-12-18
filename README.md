# VBA-CustomListBox [![Mentioned in Awesome VBA](https://awesome.re/mentioned-badge.svg)](https://github.com/sancarn/awesome-vba)

A fast, modern, pure-VBA Excel-style data grid for UserForms — packed into **a single class module** ([`src/CustomListBox.cls`](src/CustomListBox.cls)).

Works across **Excel, Word, Access, PowerPoint, and Outlook** (32-bit & 64-bit Windows, plus Mac) with zero external ActiveX controls and zero helper classes.

> Looking for exact method signatures, property defaults, or event parameters? Jump straight to the **[Complete API Reference (`API.md`)](API.md)**.

![CustomListBox Demo](images/demo.gif)

---

## Why `CustomListBox`?

If you have built UserForms in VBA, you have almost certainly run into the walls of the built-in `MSForms.ListBox`:

- Every value is flattened into a left-aligned plain string — no per-column alignment, number formatting, checkboxes, color indicators, or data bars.
- Column headers only work when bound to an Excel worksheet `RowSource`, and break as soon as you load an array.
- There is no built-in sorting, filtering, global search, column resizing, freeze panes, cell coloring, or inline editing.
- Loading `10,000+` rows or repainting custom label grids makes UserForms sluggish and flickery.

`CustomListBox` takes any standard `MSForms.Frame` on your UserForm and turns it into a responsive, virtualized grid that feels at home next to modern spreadsheet tools — while keeping the familiar `.List`, `.ListIndex`, `.Selected`, `.Value`, and `.AddItem` workflow you already know.

---

## Table of Contents

- [Installation](#installation)
- [Quick Start](#quick-start)
- [What Users Can Do Out of the Box](#what-users-can-do-out-of-the-box)
  - [Built-In Toolbar & Global Search](#1-built-in-toolbar--global-search)
  - [Sorting, Column Resizing & AutoFit](#2-sorting-column-resizing--autofit)
  - [Excel-Style Filter Dropdowns](#3-excel-style-filter-dropdowns)
  - [Cell-Range Selection, Paste, Undo/Redo & Multi-Cell Editing](#4-cell-range-selection-paste-undoredo--multi-cell-editing)
  - [Right-Click Context Menus, Column Chooser & Footer Aggregates](#5-right-click-context-menus-column-chooser--footer-aggregates)
  - [Keyboard & Mouse Shortcuts](#6-keyboard--mouse-shortcuts)
- [Developer Guide](#developer-guide)
  - [Attaching to a Frame (or Creating One Dynamically)](#attaching-to-a-frame-or-creating-one-dynamically)
  - [Loading Data, Exporting Views & Layout Persistence](#loading-data-exporting-views--layout-persistence)
  - [Configuring Columns, Flex Widths, Picklists & Summary Totals](#configuring-columns-flex-widths-picklists--summary-totals)
  - [Sorting & Filtering from Code](#sorting--filtering-from-code)
  - [Cell Styling, Row Styling & Conditional Formatting](#cell-styling-row-styling--conditional-formatting)
  - [Inline Editing, Validation & Clean Focus Exit](#inline-editing-validation--clean-focus-exit)
  - [Mouse Wheel Scrolling](#mouse-wheel-scrolling)
- [How It Stays Fast](#how-it-stays-fast)
- [API Reference & Demo](#api-reference--demo)
- [License](#license)

---

## Installation

1. Download [`src/CustomListBox.cls`](src/CustomListBox.cls) and import it into your VBA project (`File -> Import File...` in the Visual Basic Editor).
2. Place a standard `MSForms.Frame` (for example, `Frame1`) on your UserForm where you want the grid to appear — or let `CustomListBox.Create` generate the frame for you at runtime.
3. *(Optional, recommended)* For smooth mouse-wheel and touchpad scrolling, add [VBA-UserForm-MouseScroll](https://github.com/cristianbuse/VBA-UserForm-MouseScroll) to your project and call `EnableMouseScroll Me` in `UserForm_Initialize`.

That's it — no references to register, no `.ocx` / `.dll` deployment headaches, and no companion classes to keep in sync.

---

## Quick Start

Drop a `Frame` named `Frame1` onto a UserForm and paste the following into the form's code module:

```vb
Option Explicit

Private WithEvents m_grid As CustomListBox

Private Sub UserForm_Initialize()
    Set m_grid = CustomListBox.Init(Me.Frame1)
    '
    With m_grid
        .BeginUpdate
        .ShowToolbar = True
        .ShowFilters = True
        .ShowFooter = True
        .FrozenColumns = 2
        .MultiSelect = fmMultiSelectExtended
        .GridLines = lbGridBoth
        '
        .ConfigureColumn 0, "ID", 50, fmTextAlignRight, "0000"
        .ConfigureColumn 1, "Employee", 130, fmTextAlignLeft, Editable:=True
        .ConfigureColumn 2, "Department", 110, fmTextAlignLeft, ColType:=lbColColorBadge
        .ConfigureColumn 3, "Hire Date", 80, fmTextAlignCenter, "yyyy-mm-dd", Editable:=True
        .ConfigureColumn 4, "Salary", 90, fmTextAlignRight, "$#,##0", Editable:=True
        .ConfigureColumn 5, "Score", 95, fmTextAlignRight, "0.0", ColType:=lbColDataBar
        .ConfigureColumn 6, "Active", 50, fmTextAlignCenter, ColType:=lbColCheckBox, Editable:=True
        '
        ' Load any 2D Variant array (or use .BindRange / .BindListObject in Excel)
        .LoadArray BuildSampleData(), HasHeaders:=False
        .AutoFitColumns
        .EndUpdate
    End With
End Sub

' Ensures any open cell editor or filter dropdown closes cleanly when clicking outside Frame1
Private Sub Frame1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not m_grid Is Nothing Then m_grid.OnHostExit CommitChanges:=True
End Sub

Private Sub UserForm_MouseDown(ByVal Button As Integer _
                             , ByVal Shift As Integer _
                             , ByVal X As Single _
                             , ByVal Y As Single)
    If Not m_grid Is Nothing Then m_grid.OnHostExit CommitChanges:=True
End Sub
```

---

## What Users Can Do Out of the Box

Once initialized, `CustomListBox` handles day-to-day table interactions automatically without requiring extra buttons on your UserForm:

### 1. Built-In Toolbar & Global Search
At the top of the grid sits an optional command bar (`.ShowToolbar = True`) with seven configurable tools (`.ToolbarItems`):
- **Global Search (`Search:`)**: Filters across all visible text/number/date columns as you type. Highlights in blue when focused (`Ctrl+F` jumps straight to it) and shows a compact `✕` button to clear the search in one click.
- **`Filter`**: Shows or hides the Excel-style filter dropdown buttons (`▼`) on the right side of each column header (turning `Filter` off also clears active column filters, just like Excel's **Data -> Filter** toggle). Hold **`Shift` + Click** on the `Filter` pill to clear all active filters while keeping the header filter buttons visible.
- **`Freeze Left` / `Unfreeze (N)`**: Works just like Excel's Freeze Panes. Click a cell in column 3 and click `Freeze Left` — columns `0..2` strictly to the left of your active cell lock in place while the remaining columns scroll horizontally. Click again to unfreeze (or `Shift+Click` to re-freeze directly to the left of a new column).
- **`AutoFit`**: Sizes every visible column to fit its longest header and visible values.
- **`Totals`**: Shows or hides the pinned `SUBTOTAL`-style Total Row (`.ShowSummaryRow`). Automatically appears only when at least one column summary is configured (or `.ShowSummaryRow = True`), so grids without summaries stay uncluttered with zero extra controls.
- **`Zebra`**: Toggles alternating odd-row shading on and off while remembering your configured `.AlternateRowColor`.
- **`Grid`**: Cycles through `All` -> `Horizontal` -> `Vertical` -> `Off` gridlines.

### 2. Sorting, Column Resizing & AutoFit
- **Single-column sort**: Click any sortable column header to cycle **Ascending (`▲`)** -> **Descending (`▼`)** -> **Unsorted**. Numbers, currencies, dates, booleans, and badge labels sort by their real values (not raw strings), while blank cells always stay at the bottom in both ascending and descending order.
- **Multi-column sort**: Hold **`Shift`** while clicking additional column headers to build a multi-level sort (`▲1`, `▼2`, `▲3`).
- **Resize & AutoFit**: Drag the divider between two headers to widen or narrow a column, or **double-click** a header divider to auto-fit just that column.

### 3. Excel-Style Filter Dropdowns
When `.ShowFilters = True` *(enabled by default)*, each column header displays a compact dropdown button (`▼`) on its right side — highlighted in solid blue whenever that column is actively filtered. Clicking a column's filter button opens an inline dropdown panel directly below the header with two modes:

- **`Values` Tab**
  - Live search box to narrow down the distinct values in that column.
  - **`(Select All)`** checkbox that shows full check, unchecked, or an indeterminate square when only a subset is checked.
  - Smoothly scrolled virtualized checklist of distinct values — automatically scoped to rows matching your *other* active filters, just like Excel tables.
- **`Number Filters` / `Date Filters` / `Text Filters` Tab** *(chosen automatically based on the column's data)*
  - Pick an operator from a clean dropdown instead of typing symbols by hand:
    - **Number Filters**: `Equals`, `Does Not Equal`, `Greater Than`, `Greater Than Or Equal To`, `Less Than`, `Less Than Or Equal To`, and **`Between...`** (which pre-selects `>= ... And <= ...` for quick range filtering, and understands `$`, `,`, and `%` inputs).
    - **Date Filters**: `Equals`, `Does Not Equal`, `After`, `On Or After`, `Before`, `On Or Before`, and **`Between...`**.
    - **Text Filters**: `Contains`, `Does Not Contain`, `Equals`, `Does Not Equal`, `Begins With`, `Does Not Begin With`, `Ends With`, and `Does Not End With`.
  - Combine up to two clauses with **`And`** or **`Or`**, use `Tab` / `Shift+Tab` to move between value boxes, press `Enter` to apply, or click `Clear` to remove that column's filter.

### 4. Cell-Range Selection, Paste, Undo/Redo & Multi-Cell Editing
- **Contiguous 2D cell-range selection (Excel anchor behavior)**: Click any cell and `Shift+Click`, drag, or press `Shift + Arrow` keys to select a contiguous rectangle of cells (even across adjacent columns and across the freeze-pane divider). Just like Excel, the initial **anchor cell** stays active in crisp white with a blue focus border while the rest of the selected block highlights in soft blue.
- **Pinned left row-selector gutter & top-left Select-All corner (`◢`)**: When `.ShowRowSelector = True` *(enabled by default)*, a pure Excel-style shaded row-selector strip stays pinned on the far left of the grid (tinting subtly alongside active cell spans):
  - Click, drag, `Shift+Click`, or `Ctrl+Click` in the **left gutter** (or press **`Shift + Space`**) to select **entire rows** (highlighted in solid blue across the full row).
  - Click the **top-left corner (`◢`)** above the gutter to select all visible rows at once.
  - `.MultiSelect` (`fmMultiSelectExtended` by default, `fmMultiSelectMulti`, or `fmMultiSelectSingle`) controls multi-row vs. single-cell/row behavior.
- **Direct typing, searchable picklists & `Ctrl+Enter` multi-cell edit**:
  - Select a cell or a multi-cell range (for example, 5 cells in column 2) and **simply start typing** (or press `F2` / double-click / `Alt+Down`) to edit the active cell without losing your range selection. Columns configured with `.SetColumnPickList` open a live-filtered dropdown list right under the cell.
  - Press **`Enter`** to commit to the active cell only, or press **`Ctrl + Enter`** to fill **every editable cell in the selected range** at once — automatically coercing `$`, `,`, `%`, dates, numbers, picklists, and badge labels per column and firing `CellValueChanged` for each updated cell.
- **Clipboard Paste (`Ctrl+V`) & Undo/Redo (`Ctrl+Z` / `Ctrl+Y`)**:
  - Copy any cell block from Excel or another grid and press **`Ctrl + V`** (`Shift + Insert`) to paste across visible editable columns starting at the active cell (or fill the entire selected range when pasting a single value).
  - Accidental multi-cell fill, paste, checkbox toggle, or `Delete`? Press **`Ctrl + Z`** / **`Ctrl + Y`** (`Ctrl + Shift + Z`) to undo and redo up to `32` edit batches.
- **Batch checkboxes & `Delete`**: Select multiple cells in an editable `lbColCheckBox` column and press **`Space`** to check/uncheck all of them at once, or press **`Delete`** to clear all editable cells in the selection.

### 5. Right-Click Context Menus, Color Picker, Column Chooser & Footer Aggregates
- **Cell right-click menu** *(built lazily on first right-click)*: Offers **Copy**, **Copy with Headers**, **Paste**, **Pick Color...** (an inline 24-square-swatch + `#RRGGBB` / `R,G,B` color picker on editable `lbColColorBadge` and `lbColColorSwatch` columns — also opened by double-clicking or pressing `F2` on editable swatch cells, and working in Excel, Word, Access, PowerPoint, and Outlook), **Undo**, one-click **Filter to `"<Cell Value>"`** and **Exclude `"<Cell Value>"`**, **Clear Filter / Clear All Filters**, **Freeze to Left / Unfreeze Panes** (Excel-style: freezes columns strictly to the left of the clicked column), plus custom application items added in `BeforeContextMenu`.
- **Header right-click menu & Column Chooser**: Right-click any column header for **Sort Ascending / Descending**, **Clear Sort**, **Clear Filter / Clear All Filters**, **Freeze to Left / Unfreeze Panes**, **AutoFit Column / All**, **Hide Column / Show All Columns**, **Column Chooser...** (an interactive searchable checklist to toggle visible columns), and **Hide Total Row / Show Total Row** (whenever summaries are configured).
- **Excel status-bar selection aggregates**: When `.ShowFooter = True` and a multi-cell range is selected, the right side of the footer displays live **`Avg | Count | Sum`** alongside active `Frozen` / `Sorted` / `Filtered` status indicators (compacting automatically if space is tight).

### 6. Keyboard & Mouse Shortcuts

| Action | Shortcut / Gesture |
| :--- | :--- |
| Navigate cells | `Up` / `Down` / `Left` / `Right`, `PgUp` / `PgDn`, `Home` / `End` |
| Select 2D cell range (keeps Excel anchor) | `Shift + Arrows/PgUp/PgDn/Home/End`, `Shift + Click`, or mouse drag across cells |
| Select entire row(s) | Click / Drag / `Shift + Click` / `Ctrl + Click` in the **left gutter**, or press `Shift + Space` |
| Select all visible rows | Click top-left corner (`◢`) or press `Ctrl + A` |
| Start editing active cell | **Type any character directly**, press `F2`, `Backspace`, `Alt + Down` (picklist), or Double-Click cell |
| Commit edit to active cell | `Enter` (or `Tab` / `Shift + Tab` to commit and edit next/previous editable column; `Esc` cancels) |
| **Multi-cell fill across selection** | **`Ctrl + Enter`** while editing |
| Paste clipboard block / Undo / Redo | `Ctrl + V` (`Shift + Insert`), `Ctrl + Z`, `Ctrl + Y` (`Ctrl + Shift + Z`) |
| Clear editable selected cells | `Delete` |
| Toggle editable checkbox(es) | `Space` (toggles entire selected range) or Left-Click |
| Copy selection (`Ctrl + C`) | Copies the selected 2D cell block (or full rows with headers when rows are selected) |
| Open context menu | Right-Click any cell or column header (or press `Shift + F10` / `Menu` key) |
| Jump to global search | `Ctrl + F` |
| Multi-column sort | `Shift + Click` on column headers |
| Open column filter menu | Click `▼` on the right side of any column header |
| Auto-fit single column | Double-Click the right border of a column header |
| Clear all active filters | `Esc` (when grid has focus) or `Shift + Click` on the toolbar `Filter` button |

---

## Developer Guide

> **Note on Indexing:** Every row and column index in `CustomListBox` is **`0`-based** (`0 To ListCount - 1` and `0 To ColumnCount - 1`) and uses `Long` integers, so you never hit VBA's `32,767` `Integer` limit.

### Attaching to a Frame (or Creating One Dynamically)

Most of the time you will draw a `Frame` in the UserForm designer so you can see its position and size visually, then initialize `CustomListBox` on it (you can host as many independent `CustomListBox` grids on the same UserForm as you need — `Me.Frame1`, `Me.Frame2`, etc.):

```vb
Set m_grid = CustomListBox.Init(Me.Frame1)
```

If you build forms dynamically from code, `Create` adds the host `Frame` to any UserForm, MultiPage `Page`, or parent `Frame` and initializes it in one step:

```vb
Set m_grid = CustomListBox.Create(Me, LeftPt:=12, TopPt:=12, WidthPt:=520, HeightPt:=300)
```

**Tip — Batching setup with `BeginUpdate` / `EndUpdate`:**
Whenever you change several properties at once (configuring columns, loading rows, applying styles, auto-fitting), wrap them in `.BeginUpdate` ... `.EndUpdate`. The grid defers layout and painting until `.EndUpdate` so everything renders in a single pass.

---

### Loading Data, Exporting Views & Layout Persistence

You can populate the grid in whichever way fits your project best:

```vb
' 1. Fastest & host-independent: any 1D or 2D Variant array (any LBound, e.g. 0-based or 1-based!)
m_grid.LoadArray myArray, HasHeaders:=False

' 2. Directly from an Excel Range or Excel Table (ListObject) — late-bound, copies number formats & alignments!
m_grid.BindRange Sheet1.Range("A1:G500"), HasHeaders:=True, CopyFormats:=True
m_grid.BindListObject Sheet1.ListObjects("tblEmployees"), CopyFormats:=True

' 3. Classic ListBox style: assign .List or append/insert individual rows
m_grid.List = myArray
m_grid.AddItem Array(1042, "Elena Vance", "Engineering", Date, 115000@, True)
```

#### Understanding `ViewRow` vs. `SourceRow`
Because users can sort and filter the grid at any time, `CustomListBox` never scrambles or deletes your underlying array when sorting or filtering. Instead, it maintains two row concepts:

- **`ViewRow` (`0 To ListCount - 1`)**: The row's current visual position on screen *after* sorting and filtering. Familiar `ListBox` members like `.List(viewRow, col)`, `.ListIndex`, `.Selected(viewRow)`, and `.RemoveItem(viewRow)` use `ViewRow`.
- **`SourceRow` (`0 To TotalRowCount - 1`)**: The row's permanent index in the loaded dataset. Events like `CellValueChanged` and `FormatCell`, as well as `.SourceList(sourceRow, col)` and `.SetCellStyle(sourceRow, col, ...)`, use `SourceRow` so edits and styles always stay attached to the right record!

Need to convert between the two? Use `m_grid.ViewToSourceRow(viewRow)` and `m_grid.SourceToViewRow(sourceRow)`.

#### Exporting Filtered Views & Persisting User Layouts
```vb
' Export the currently filtered & sorted projection to a 1-based Variant array or directly to an Excel Range
Dim exported As Variant
exported = m_grid.ToArray(VisibleOnly:=True, IncludeHeaders:=True, VisibleColumnsOnly:=True, OneBased:=True)
m_grid.ToRange Sheet2.Range("A1"), VisibleOnly:=True, IncludeHeaders:=True, VisibleColumnsOnly:=True

' Persist and restore column widths, hidden columns, freeze panes, sort rules, summaries, and filters
Dim savedState As String
savedState = m_grid.SaveLayout(IncludeFilters:=True, IncludeSort:=True)
m_grid.LoadLayout savedState
```

---

### Configuring Columns, Flex Widths, Picklists & Summary Totals

Use `.ConfigureColumn` to set up headers, widths, alignment, VBA `Format$` strings, editability, and visual renderers in one readable line per column:

| `lbColumnType` | What It Renders | Expected Cell Value |
| :--- | :--- | :--- |
| `lbColText` *(default)* | Crisp text, numbers, currencies, percentages, or dates formatted with `NumberFormat` (`"$#,##0"`, `"yyyy-mm-dd"`, `"0.0%"`, etc.). | Any scalar (`String`, `Double`, `Currency`, `Date`, `Long`) |
| `lbColCheckBox` | Centered modern checkbox (`✔`). Interactive when `Editable:=True`, read-only indicator when `Editable:=False`. | `Boolean` or numeric (`True`/`False`, `1`/`0`) |
| `lbColDataBar` | Proportional horizontal bar drawn behind the formatted number, scaled automatically between the column's `Min` and `Max`. | Numeric value (`Double`, `Long`, `Currency`) |
| `lbColColorBadge` | Small bordered color square next to a text label — great for statuses, categories, or departments. | `"RGB|Label"` string (e.g. `CStr(RGB(16, 185, 129)) & "\|Active"`) or plain text + `SetCellStyle(..., SwatchColor:=...)` |
| `lbColColorSwatch` | Centered color rectangle filling the cell (unsortable by default). | `Long` `RGB(...)` color value |

> **Hiding ID columns:** Set a column's width to `0` (or `.ColumnVisible(col) = False`) to hide internal IDs or keys from the user while still reading them via `.BoundColumn` / `.Value` / `.SelectedValues`!

#### Proportional (`*`) Column Sizing, Dropdown Picklists & Pinned `SUBTOTAL` Summaries
```vb
' Proportional star widths: Employee (2*) and Department (1*) expand to fill remaining frame width
m_grid.ColumnWidths = "50; 2*; 1*; 85; 95"

' Attach a searchable dropdown picklist to editable columns
m_grid.SetColumnPickList Col:=2, Items:=Array("Engineering", "Product", "Operations", "Architecture"), StrictMatch:=True

' Pin a lazy SUBTOTAL-style summary bar above the footer (updates live as rows are filtered or edited!)
m_grid.SetColumnSummary Col:=0, SummaryType:=lbSumCustom, CustomText:="Total"
m_grid.SetColumnSummary Col:=1, SummaryType:=lbSumCount
m_grid.SetColumnSummary Col:=4, SummaryType:=lbSumSum
m_grid.SetColumnSummary Col:=5, SummaryType:=lbSumAverage
```

---

### Sorting & Filtering from Code

Everything the user can do interactively is also available from VBA:

```vb
' Sort by Department ascending, then by Salary descending
m_grid.SortBy Col:=2, Direction:=lbSortAscending
m_grid.SortBy Col:=4, Direction:=lbSortDescending, AppendMultiSort:=True

' Apply a global search or programmatic column filter
m_grid.GlobalFilter = "London"
m_grid.ColumnFilter(4) = ">=100000"   ' Supports >=, <=, >, <, =, <>, and * / ? wildcards

' Reset filters or sort order
m_grid.ClearFilters
m_grid.ClearSort
```

---

### Cell Styling, Row Styling & Conditional Formatting

You have two ways to customize colors and font weights — and both **survive sorting, filtering, hovering, and row selection** without ever losing formatting:

1. **Declarative Styles (`SetRowStyle` / `SetCellStyle`)** — Set once after loading data:
   ```vb
   ' Highlight source row 5 in soft yellow
   m_grid.SetRowStyle SourceRow:=5, BackColor:=RGB(254, 249, 195)

   ' Emphasize a specific cell in bold amber
   m_grid.SetCellStyle SourceRow:=2 _
                     , Col:=1 _
                     , BackColor:=RGB(254, 249, 195) _
                     , ForeColor:=RGB(133, 77, 14) _
                     , Bold:=True
   ```

2. **Dynamic Conditional Formatting (`FormatCell` event)** — Fired only for newly entering or invalidated visible rows, making rule-based formatting effortless even on `25,000` rows:
   ```vb
   Private Sub m_grid_FormatCell(ByVal SourceRow As Long _
                               , ByVal Col As Long _
                               , ByVal Value As Variant _
                               , ByRef BackColor As Long _
                               , ByRef ForeColor As Long _
                               , ByRef Bold As Boolean)
       If Col = 6 And IsNumeric(Value) Then
           If CDbl(Value) < 0# Then
               ForeColor = RGB(220, 38, 38) ' Red negative delta
               Bold = True
           ElseIf CDbl(Value) >= 0.1 Then
               ForeColor = RGB(22, 163, 74) ' Green strong positive delta
               Bold = True
           End If
       End If
   End Sub
   ```

---

### Inline Editing, Validation & Clean Focus Exit

When a user edits a cell (by typing directly, pressing `F2` / double-clicking, or filling a selected range with `Ctrl+Enter`), clears cells (`Delete`), or toggles editable checkboxes (`Space` / click), `CellValueChanged` fires *before* each new value is stored, letting you validate, normalize, or cancel the change:

```vb
Private Sub m_grid_CellValueChanged(ByVal SourceRow As Long _
                                  , ByVal Col As Long _
                                  , ByVal OldValue As Variant _
                                  , ByRef NewValue As Variant _
                                  , ByRef Cancel As Boolean)
    If Col = 4 Then ' Salary column
        If Not IsNumeric(NewValue) Or CDbl(NewValue) < 0 Then
            MsgBox "Please enter a non-negative salary.", vbExclamation
            Cancel = True
        End If
    End If
End Sub
```

**Important — Wiring `OnHostExit`:**
Because `CustomListBox` lives inside an `MSForms.Frame`, MSForms only notifies the *UserForm* (via `Frame1_Exit`) when the user clicks an external button or textbox outside that frame. Adding these two one-liners to your UserForm guarantees that any open cell editor or filter dropdown commits and closes neatly when focus leaves the grid:

```vb
Private Sub Frame1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not m_grid Is Nothing Then m_grid.OnHostExit CommitChanges:=True
End Sub

Private Sub UserForm_MouseDown(ByVal Button As Integer _
                             , ByVal Shift As Integer _
                             , ByVal X As Single _
                             , ByVal Y As Single)
    If Not m_grid Is Nothing Then m_grid.OnHostExit CommitChanges:=True
End Sub
```

---

### Mouse Wheel Scrolling

`CustomListBox` uses genuine `MSForms.Frame` scrollbars for both its main body and its filter checklist dropdown — no standalone `ScrollBar` hacks. Because of this, [VBA-UserForm-MouseScroll](https://github.com/cristianbuse/VBA-UserForm-MouseScroll) works out of the box across the frozen pane, the scrollable pane, and the open filter dropdown:

```vb
Private Sub UserForm_Initialize()
    Set m_grid = CustomListBox.Init(Me.Frame1)
    ' ... configure & load data ...
    EnableMouseScroll Me
End Sub
```

---

## How It Stays Fast

- **2D Viewport Virtualization & Lazy Control Allocation**: Whether you load `5` rows or `50,000` rows — and whether your table has `5` columns or `30` columns — `CustomListBox` sizes its row pool strictly to `Min(ListCount, MaxVisibleRows)` and lazily allocates body cell/shape controls **only for columns currently visible in the horizontal viewport** (materializing off-screen columns seamlessly the first time you scroll right). Toolbar pills, header sort indicators, non-scrolling filter dropdown frames, summary totals, zebra row bands, checkbox glyphs, and cell backgrounds are all instantiated lazily on demand, while hover highlights, active outlines, 2D cell-range selections, and row-selector gutter spans use single global overlay boxes and horizontal/vertical gridlines use paired 2-row / 2-column hollow border boxes to cut MSForms control count in half.
- **No `32,767 pt` or Sub-Pixel Scroll Wall**: Standard MSForms frames break when `ScrollHeight` exceeds `32,767` points (~1,800 rows) and lose sub-pixel GDI precision past `12,288 pt` (`16,384 px`). `CustomListBox` keeps up to `9,990 pt` (~600 rows) in native hardware-blitted scroll mode and automatically switches to pixel-snapped proportional scroll windowing beyond that threshold for pixel-exact rendering at any scale.
- **Hardware Horizontal Scroll & Ring-Buffer Vertical Shift**: Hit-test overlays and vertical gridlines span the full scroll canvas at `(0, 0)`, so pure horizontal scrolling delegates directly to MSForms' native GDI viewport scroll (only 1 COM property update per tick — zero cell repaints), and sub-row touchpad micro-scrolls exit with zero COM calls. Vertical scrolling maps rows to pool slots via `vRow Mod poolCount`: surviving visible rows skip repainting completely in Tier 1, and shift only `.Top` coordinates in Tier 2 (`9,990 pt+`) without re-running `Format$` or `FormatCell`.
- **UDT Shadow Caches, `O(1)` Linked Styles & Shared Display Cache**: Every pooled cell and shape caches its geometry, caption, colors, and font state in pure-VBA UDTs (`PoolCellCache` / `PoolRectCache`) alongside pre-bound `MSForms.NewFont` references inside a fixed Z-order stack, `SetCellStyle` uses an intrusive `O(1)` per-row singly linked list, and a shared per-cell display cache feeds rendering, searching, filtering, auto-fit, and TSV export without repeating `Format$`.
- **Transitive Pre-Keyed Sort & Cached Search**: Sorting pre-extracts typed `Double` and lowercase `String` keys in a single `O(N)` pass so `MergeSort` runs a strict transitive total order with pure binary/numeric comparisons; global search reuses a zero-allocation buffer and narrows incrementally as you keep typing; distinct filter values use a dynamically sized `O(N)` hash table and `O(log K)` binary search.

---

## API Reference & Demo

- **[Complete API Reference (`API.md`)](API.md)** — Full list of enums, lifecycle methods, data loaders, column settings, selection helpers, styling properties, and events.
- **Interactive Demo** — Open `VBA CustomListBox_Demo.xlsm` (or inspect [`src/demo/frmDemo.frm`](src/demo/frmDemo.frm) and [`src/demo/DEMO.bas`](src/demo/DEMO.bas)) and run `ShowDemoForm` to try freeze panes, pinned `SUBTOTAL` summary totals (toggleable via the `Totals` toolbar button or header menu), searchable `Region` picklist + `Ctrl+Enter` multi-cell editing, `Ctrl+V` paste & `Ctrl+Z` undo, right-click context menus (including the square-swatch Color Picker and Column Chooser), header-right `Values` + `Number / Date / Text Filters` dropdowns, conditional formatting, modeless mouse-wheel scrolling, and the **25,000-row** stress test (press `Esc` to close the demo form when no filter/editor is active).

---

## License

MIT License — Copyright (c) Cristian Buse. See [`LICENSE`](LICENSE) for details.
