VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CustomListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'''=============================================================================
''' VBA-CustomListBox
''' --------------------------------------------------------
''' https://github.com/cristianbuse/VBA-CustomListBox
''' --------------------------------------------------------
''' MIT License
'''
''' Copyright (c) 2022 Cristian Buse
'''
''' Permission is hereby granted, free of charge, to any person obtaining a copy
''' of this software and associated documentation files (the "Software"), to
''' deal in the Software without restriction, including without limitation the
''' rights to use, copy, modify, merge, publish, distribute, sublicense, and/or
''' sell copies of the Software, and to permit persons to whom the Software is
''' furnished to do so, subject to the following conditions:
'''
''' The above copyright notice and this permission notice shall be included in
''' all copies or substantial portions of the Software.
'''
''' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
''' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
''' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
''' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
''' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING
''' FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS
''' IN THE SOFTWARE.
'''=============================================================================

Option Explicit

'===============================================================================
' Public Enumerations
'===============================================================================
Public Enum lbColumnType
    lbColText = 0          ' Formatted text / number / date (via ColumnFormat)
    lbColCheckBox = 1      ' Interactive or read-only checkbox
    lbColColorSwatch = 2   ' Aligned color rectangle (value = Long RGB)
    lbColColorBadge = 3    ' Color square + text (e.g. SwatchColor + text or "RGB|Text")
    lbColDataBar = 4       ' Proportional horizontal bar behind numeric value
End Enum

Public Enum lbSortDirection
    lbSortNone = 0
    lbSortAscending = 1
    lbSortDescending = -1
End Enum

Public Enum lbGridLines
    lbGridNone = 0
    lbGridHorizontal = 1
    lbGridVertical = 2
    lbGridBoth = 3
End Enum

Public Enum lbToolbarItems
    lbToolNone = 0
    lbToolSearch = 1
    lbToolFilter = 2
    lbToolFreeze = 4
    lbToolAutoFit = 8
    lbToolGridLines = 16
    lbToolZebra = 32
    lbToolSummary = 64
    lbToolAll = 127
End Enum

Public Enum lbSummaryType
    lbSumNone = 0
    lbSumSum = 1
    lbSumAverage = 2
    lbSumCount = 3
    lbSumCountNumbers = 4
    lbSumMin = 5
    lbSumMax = 6
    lbSumCustom = 7
End Enum

'===============================================================================
' Win32 API Declarations (DPI & Modifier Key State)
'===============================================================================
#If Mac Then
#ElseIf VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
    Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
#End If

Private Const LOGPIXELSX As Long = 88
Private Const LOGPIXELSY As Long = 90
Private Const KEY_PRESSED_MASK As Integer = &HFF80

' MSForms Control ProgIDs
Private Const PROG_FRAME As String = "Forms.Frame.1"
Private Const PROG_LABEL As String = "Forms.Label.1"
Private Const PROG_IMAGE As String = "Forms.Image.1"
Private Const PROG_TEXTBOX As String = "Forms.TextBox.1"

' MSForms sub-pixel-exact coordinate ceiling (< 16,384 px = 12,288 pt where FM20 GDI transform begins +-1 px wobble)
Private Const MAX_SAFE_SCROLL_PT As Single = 9990!
Private Const MAX_DISP_CACHE_CELLS As Long = 2000000
Private Const RESIZE_GRIP_PT As Single = 3!
Private Const MIN_COL_WIDTH_PT As Single = 18!
Private Const SWATCH_INSET_PT As Single = 2.25!
Private Const UNICODE_HEAVY_CHECK As Long = &H2714& ' Unicode checkmark (Segoe UI Symbol)
Private Const UNICODE_MULTIPLY_X As Long = &H2715&  ' Clear search 'x' glyph
Private Const TOOL_HIT_CLEAR_SEARCH As Long = 99
Private Const TOOL_PILL_COUNT As Long = 6
Private Const FLT_DROP_POOL_SIZE As Long = 10
Private Const FLT_BTN_SIZE_PT As Single = 12.75!
Private Const FLT_OP_MAX_ITEMS As Long = 9
Private Const CTX_MENU_MAX_ITEMS As Long = 20
Private Const CLR_PICK_COUNT As Long = 24
Private Const MAX_UNDO_STEPS As Long = 32
Private Const ROW_GUTTER_W_PT As Single = 13.5!
Private Const UNICODE_CORNER_ALL As Long = &H25E2&  ' Excel-style corner select-all triangle

'===============================================================================
' Internal UDTs & Filter Enums (Zero child classes, zero circular references)
'===============================================================================
Private Enum ColFilterDataKind
    cfkText = 0
    cfkNumber = 1
    cfkDate = 2
    cfkBoolean = 3
End Enum

Private Enum DropPopupMode
    dpmFilter = 0
    dpmColChooser = 1
    dpmPickList = 2
End Enum

Private Type ContextMenuEntry
    ActionKey As String
    Caption As String
    ShortcutText As String
    BeginGroup As Boolean
    TopPt As Single
    HeightPt As Single
End Type

Private Enum CondOpCode
    copNone = 0
    copEquals = 1            ' =
    copNotEquals = 2         ' <>
    copGreater = 3           ' >  (Date: After)
    copGreaterEq = 4         ' >= (Date: On Or After)
    copLess = 5              ' <  (Date: Before)
    copLessEq = 6            ' <= (Date: On Or Before)
    copContains = 7          ' Contains
    copNotContains = 8       ' Does Not Contain
    copBeginsWith = 9        ' Begins With
    copNotBeginsWith = 10    ' Does Not Begin With
    copEndsWith = 11         ' Ends With
    copNotEndsWith = 12      ' Does Not End With
    copBetweenPreset = 99    ' UI preset -> Op1: >=, Join: And, Op2: <=
End Enum

Private Type ColumnSpec
    Header As String
    Width As Single
    FlexWeight As Single         ' > 0! when proportional '*' sizing is enabled
    Left As Single               ' Local Left within its pane (frozen or scrollable)
    IsFrozen As Boolean
    Align As MSForms.fmTextAlign
    NumberFormat As String
    ColType As lbColumnType
    Visible As Boolean
    Revealed As Boolean
    Sortable As Boolean
    Editable As Boolean
    SummaryType As lbSummaryType
    SummaryText As String
    HasPickList As Boolean
    PickListStrict As Boolean
    PickListCount As Long
    PickListItems() As String
    FilterText As String
    HasValueSet As Boolean
    AllowedSetCount As Long
    AllowedValues() As String    ' Sorted lowercase formatted strings (O(log K) binary search)
    ValueSetSummary As String
    HasCondFilter As Boolean
    CondDataKind As ColFilterDataKind
    CondOp1 As CondOpCode
    CondVal1 As String
    CondJoinOr As Boolean
    CondOp2 As CondOpCode
    CondVal2 As String
    CondSummary As String
    DataBarColor As Long
    MinVal As Double
    MaxVal As Double
    StatsValid As Boolean
    ' Precomputed pixel-snapped cell geometry (updated in ComputeColumnGeometry)
    TextLeftPt As Single
    TextWidthPt As Single
    SwatchLeftPt As Single
    SwatchWPt As Single
    BadgeSwatchLeftPt As Single
    BadgeTextLeftPt As Single
    BadgeTextWidthPt As Single
    ChkSzPt As Single
    ChkLeftPt As Single
    ChkTxtLeftPt As Single
    BarLeftPt As Single
    BarMaxWPt As Single
End Type

Private Type SortRule
    Col As Long
    Direction As lbSortDirection
End Type

Private Type StyleFlags
    HasBackColor As Boolean
    BackColor As Long
    HasForeColor As Boolean
    ForeColor As Long
    HasBold As Boolean
    Bold As Boolean
    HasItalic As Boolean
    Italic As Boolean
    HasSwatchColor As Boolean
    SwatchColor As Long
    HasCellOverrides As Boolean
    FirstCellStylePlusOne As Long
End Type

Private Type CellStyleEntry
    SourceRow As Long
    Col As Long
    NextInRowPlusOne As Long
    Style As StyleFlags
End Type

Private Type PoolCellCache
    LeftPt As Single
    TopPt As Single
    WidthPt As Single            ' < 0! indicates uninitialized/cold cache
    HeightPt As Single
    Caption As String
    Align As MSForms.fmTextAlign
    ForeColor As Long
    FontSize As Single
    IsCheckGlyph As Boolean
    Bold As Boolean
    Italic As Boolean
    Visible As Boolean
End Type

Private Type PoolRectCache
    LeftPt As Single
    TopPt As Single
    WidthPt As Single            ' < 0! indicates uninitialized/cold cache
    HeightPt As Single
    BackColor As Long
    BorderStyle As MSForms.fmBorderStyle
    BorderColor As Long
    Visible As Boolean
End Type

Private Type PoolRowSlot
    BoundViewRow As Long
    BoundSrcRow As Long
    BoundSelected As Boolean
    HasVisibleControls As Boolean
    TopPt As Single
    ScrollBandW As Single
    FrzWidthPt As Single
    FrozenRowBand As MSForms.Label
    FrzBandCache As PoolRectCache
    FrozenHorzLine As MSForms.Label
    FrzHLineCache As PoolRectCache
    RowBand As MSForms.Label
    RowBandCache As PoolRectCache
    HorzLine As MSForms.Label
    HLineCache As PoolRectCache
    CellBgs() As MSForms.Label
    CellBgCache() As PoolRectCache
    CellShapes() As MSForms.Label
    CellShapeCache() As PoolRectCache
    Cells() As MSForms.Label
    CellFonts() As MSForms.NewFont
    CellCache() As PoolCellCache
    CellPaneIsFrozen() As Boolean
    CellCapCount As Long
End Type

Private Enum FilterOpKind
    fltSubstrBinary = 0
    fltWildcard = 1
    fltNumOp = 2
    fltDateOp = 3
    fltTextEq = 4
    fltTextNe = 5
    fltValueSet = 6
    fltCustomCond = 7
End Enum

Private Type CompiledClause
    Op As CondOpCode
    DataKind As ColFilterDataKind
    RhsNum As Double
    RhsDate As Date
    RhsLower As String
    LenRhs As Long
    IsValid As Boolean
End Type

Private Type CompiledColFilter
    Col As Long
    OpKind As FilterOpKind
    CmpOp As Long        ' 1:>=, 2:<=, 3:<>, 4:>, 5:<, 6:=
    RhsNum As Double
    RhsDate As Date
    RhsLower As String
    NeedsFormat As Boolean
    Clause1 As CompiledClause
    HasClause2 As Boolean
    JoinOr As Boolean
    Clause2 As CompiledClause
End Type

Private Type InputModeState
    Active As Boolean
    ViewRow As Long
    SourceRow As Long
    Col As Long
End Type

Private Type FilterDropSlot
    ChkBox As MSForms.Label
    ChkMark As MSForms.Label
    TxtLbl As MSForms.Label
    BoundVisIdx As Long
    BoundItemIdx As Long
    BoundChecked As Boolean
    TopPt As Single
End Type

Private Type UndoCellEntry
    SourceRow As Long
    Col As Long
    OldVal As Variant
    NewVal As Variant
    HadSwatchOvr As Boolean
    OldSwatchOvr As Long
End Type

Private Type UndoBatch
    Count As Long
    AnchorSrcRow As Long
    AnchorCol As Long
    Items() As UndoCellEntry
End Type

'===============================================================================
' Events
'===============================================================================
Public Event Click()
Public Event Change()
Public Event CellClick(ByVal ViewRow As Long, ByVal Col As Long, ByVal Button As Integer, ByVal Shift As Integer)
Public Event CellDblClick(ByVal ViewRow As Long, ByVal Col As Long, ByRef CancelEdit As Boolean)
Public Event CellValueChanged(ByVal SourceRow As Long, ByVal Col As Long, ByVal OldValue As Variant, ByRef NewValue As Variant, ByRef Cancel As Boolean)
Public Event HeaderClick(ByVal Col As Long, ByVal Shift As Integer, ByRef CancelSort As Boolean)
Public Event FormatCell(ByVal SourceRow As Long, ByVal Col As Long, ByVal Value As Variant, ByRef BackColor As Long, ByRef ForeColor As Long, ByRef Bold As Boolean)
Public Event FilterChanged(ByVal VisibleCount As Long, ByVal TotalCount As Long)
Public Event BeforeContextMenu(ByVal IsHeader As Boolean, ByVal ViewRow As Long, ByVal Col As Long, ByRef Cancel As Boolean)
Public Event ContextMenuClick(ByVal ActionKey As String, ByVal ViewRow As Long, ByVal Col As Long)
Public Event KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

'===============================================================================
' WithEvents UI Sinks (Singleton sinks - no control arrays needed)
'===============================================================================
Private WithEvents m_hostFrame As MSForms.Frame
Attribute m_hostFrame.VB_VarHelpID = -1
Private WithEvents m_frozenHeaderFrame As MSForms.Frame
Attribute m_frozenHeaderFrame.VB_VarHelpID = -1
Private WithEvents m_headerFrame As MSForms.Frame
Attribute m_headerFrame.VB_VarHelpID = -1
Private WithEvents m_frozenBodyFrame As MSForms.Frame
Attribute m_frozenBodyFrame.VB_VarHelpID = -1
Private WithEvents m_bodyFrame As MSForms.Frame
Attribute m_bodyFrame.VB_VarHelpID = -1
Private WithEvents m_frozenHeaderOverlay As MSForms.Image
Attribute m_frozenHeaderOverlay.VB_VarHelpID = -1
Private WithEvents m_headerOverlay As MSForms.Image
Attribute m_headerOverlay.VB_VarHelpID = -1
Private WithEvents m_frozenBodyOverlay As MSForms.Image
Attribute m_frozenBodyOverlay.VB_VarHelpID = -1
Private WithEvents m_bodyOverlay As MSForms.Image
Attribute m_bodyOverlay.VB_VarHelpID = -1
Private WithEvents m_inputBox As MSForms.TextBox
Attribute m_inputBox.VB_VarHelpID = -1
Private WithEvents m_searchFrame As MSForms.Frame
Attribute m_searchFrame.VB_VarHelpID = -1
Private WithEvents m_searchBox As MSForms.TextBox
Attribute m_searchBox.VB_VarHelpID = -1
Private WithEvents m_searchIconHit As MSForms.Image
Attribute m_searchIconHit.VB_VarHelpID = -1
Private WithEvents m_searchClearHit As MSForms.Image
Attribute m_searchClearHit.VB_VarHelpID = -1
Private WithEvents m_toolbarFrame As MSForms.Frame
Attribute m_toolbarFrame.VB_VarHelpID = -1
Private WithEvents m_toolbarOverlay As MSForms.Image
Attribute m_toolbarOverlay.VB_VarHelpID = -1
Private WithEvents m_fltDropTopFrame As MSForms.Frame
Attribute m_fltDropTopFrame.VB_VarHelpID = -1
Private WithEvents m_fltDropSearch As MSForms.TextBox
Attribute m_fltDropSearch.VB_VarHelpID = -1
Private WithEvents m_fltDropTopOverlay As MSForms.Image
Attribute m_fltDropTopOverlay.VB_VarHelpID = -1
Private WithEvents m_fltDropListFrame As MSForms.Frame
Attribute m_fltDropListFrame.VB_VarHelpID = -1
Private WithEvents m_fltDropListOverlay As MSForms.Image
Attribute m_fltDropListOverlay.VB_VarHelpID = -1
Private WithEvents m_fltDropCondFrame As MSForms.Frame
Attribute m_fltDropCondFrame.VB_VarHelpID = -1
Private WithEvents m_fltDropCondOverlay As MSForms.Image
Attribute m_fltDropCondOverlay.VB_VarHelpID = -1
Private WithEvents m_fltVal1Box As MSForms.TextBox
Attribute m_fltVal1Box.VB_VarHelpID = -1
Private WithEvents m_fltVal2Box As MSForms.TextBox
Attribute m_fltVal2Box.VB_VarHelpID = -1
Private WithEvents m_fltDropBotFrame As MSForms.Frame
Attribute m_fltDropBotFrame.VB_VarHelpID = -1
Private WithEvents m_fltOpMenuFrame As MSForms.Frame
Attribute m_fltOpMenuFrame.VB_VarHelpID = -1
Private WithEvents m_fltOpMenuOverlay As MSForms.Image
Attribute m_fltOpMenuOverlay.VB_VarHelpID = -1
Private WithEvents m_fltDropBotOverlay As MSForms.Image
Attribute m_fltDropBotOverlay.VB_VarHelpID = -1
Private WithEvents m_focusSink As MSForms.TextBox
Attribute m_focusSink.VB_VarHelpID = -1
Private WithEvents m_frozenSummaryFrame As MSForms.Frame
Attribute m_frozenSummaryFrame.VB_VarHelpID = -1
Private WithEvents m_summaryFrame As MSForms.Frame
Attribute m_summaryFrame.VB_VarHelpID = -1
Private WithEvents m_frozenSummaryOverlay As MSForms.Image
Attribute m_frozenSummaryOverlay.VB_VarHelpID = -1
Private WithEvents m_summaryOverlay As MSForms.Image
Attribute m_summaryOverlay.VB_VarHelpID = -1
Private WithEvents m_ctxMenuFrame As MSForms.Frame
Attribute m_ctxMenuFrame.VB_VarHelpID = -1
Private WithEvents m_ctxMenuOverlay As MSForms.Image
Attribute m_ctxMenuOverlay.VB_VarHelpID = -1
Private WithEvents m_clrPickFrame As MSForms.Frame
Attribute m_clrPickFrame.VB_VarHelpID = -1
Private WithEvents m_clrPickOverlay As MSForms.Image
Attribute m_clrPickOverlay.VB_VarHelpID = -1
Private WithEvents m_clrHexBox As MSForms.TextBox
Attribute m_clrHexBox.VB_VarHelpID = -1
#If Mac Then
#Else
Private WithEvents m_font As stdole.StdFont
Attribute m_font.VB_VarHelpID = -1
#End If

'===============================================================================
' Chrome & Control Pool Members
'===============================================================================
Private m_isInitialized As Boolean
Private m_nextInstId As Long
Private m_ctlPrefix As String
Private m_bodyZOrderDirty As Boolean
Private m_inputParent As MSForms.Frame
Private m_toolbarBg As MSForms.Label
Private m_toolbarLine As MSForms.Label
Private m_searchIcon As MSForms.Label
Private m_searchClearLbl As MSForms.Label
Private m_isSearchFocused As Boolean
Private m_toolPillBg(0 To TOOL_PILL_COUNT - 1) As MSForms.Label
Private m_toolPillTxt(0 To TOOL_PILL_COUNT - 1) As MSForms.Label
Private m_toolPillLeft(0 To TOOL_PILL_COUNT - 1) As Single
Private m_toolPillWidth(0 To TOOL_PILL_COUNT - 1) As Single
Private m_toolPillVis(0 To TOOL_PILL_COUNT - 1) As Boolean
Private m_hoverToolIdx As Long
Private m_suppressSearchEvent As Boolean

Private m_headerBg As MSForms.Label
Private m_cornerBg As MSForms.Label
Private m_cornerGlyph As MSForms.Label
Private m_cornerRightDiv As MSForms.Label
Private m_gutterBaseBg As MSForms.Label
Private m_gutterHoverBox As MSForms.Label
Private m_gutterSpanBox As MSForms.Label
Private m_gutterRightLine As MSForms.Label
Private m_frozenHoverBand As MSForms.Label
Private m_hoverBand As MSForms.Label
Private m_frozenSelRangeBox As MSForms.Label
Private m_selRangeBox As MSForms.Label
Private m_frozenActCellBg As MSForms.Label
Private m_actCellBg As MSForms.Label
Private m_frozenBottomGridLine As MSForms.Label
Private m_bottomGridLine As MSForms.Label
Private m_rightMaskStrip As MSForms.Label
Private m_frozenActRowBox As MSForms.Label
Private m_actRowBox As MSForms.Label
Private m_headerLine As MSForms.Label
Private m_freezeLine As MSForms.Label
Private m_frozenBottomFiller As MSForms.Label
Private m_frozenActiveCellBox As MSForms.Label
Private m_activeCellBox As MSForms.Label
Private m_footerLine As MSForms.Label
Private m_footerBg As MSForms.Label
Private m_footerLabel As MSForms.Label
Private m_footerRightLabel As MSForms.Label
Private m_emptyLabel As MSForms.Label
Private m_measureLabel As MSForms.Label

Private m_headerLabels() As MSForms.Label
Private m_headerSortLabels() As MSForms.Label
Private m_frzHeaderDividers() As MSForms.Label
Private m_frzHeaderDivCap As Long
Private m_frzHeaderDivCount As Long
Private m_headerDividers() As MSForms.Label
Private m_headerDivCap As Long
Private m_headerDivCount As Long
Private m_filterDropBtnBg() As MSForms.Label
Private m_filterDropBtns() As MSForms.Label
Private m_frzVertGridLines() As MSForms.Label
Private m_frzVertGridCap As Long
Private m_frzVertGridCount As Long
Private m_vertGridLines() As MSForms.Label
Private m_vertGridCap As Long
Private m_vertGridCount As Long
Private m_colPaneIsFrozen() As Boolean
Private m_headerColCap As Long
Private m_headerZOrderDirty As Boolean
Private m_layoutSyncedBounds As Boolean
Private m_hoverFilterBtnCol As Long

' Lazy Pinned Summary / Totals Row chrome & state (0 controls allocated at Init unless used)
Private m_summaryBuilt As Boolean
Private m_showSummaryRow As Boolean
Private m_hasSummaryPane As Boolean
Private m_summaryHeight As Single
Private m_summaryLine As MSForms.Label
Private m_summaryBg As MSForms.Label
Private m_summaryCornerBg As MSForms.Label
Private m_summaryCornerRightDiv As MSForms.Label
Private m_summaryLabels() As MSForms.Label
Private m_summaryColPaneIsFrozen() As Boolean
Private m_summaryColCap As Long
Private m_frzSummaryDividers() As MSForms.Label
Private m_frzSummaryDivCap As Long
Private m_frzSummaryDivCount As Long
Private m_summaryDividers() As MSForms.Label
Private m_summaryDivCap As Long
Private m_summaryDivCount As Long
Private m_summaryZOrderDirty As Boolean

' Excel-style Checkbox & Custom Operator Filter Dropdown controls & state
Private m_fltTabBg(0 To 1) As MSForms.Label
Private m_fltTabTxt(0 To 1) As MSForms.Label
Private m_fltTabLeft(0 To 1) As Single
Private m_fltTabW(0 To 1) As Single
Private m_fltShowTabs As Boolean
Private m_fltActiveTab As Long           ' 0 = Values, 1 = Number/Date/Text Filters
Private m_fltHoverTab As Long            ' -1 = none, 0, 1
Private m_fltDropSearchWrap As MSForms.Label
Private m_fltDropSearchHint As MSForms.Label
Private m_fltDropAllBg As MSForms.Label
Private m_fltDropAllBox As MSForms.Label
Private m_fltDropAllDot As MSForms.Label
Private m_fltDropAllChk As MSForms.Label
Private m_fltDropAllLbl As MSForms.Label
Private m_fltDropHoverBand As MSForms.Label
Private m_fltDropPool(0 To FLT_DROP_POOL_SIZE - 1) As FilterDropSlot
Private m_fltDropEmptyLbl As MSForms.Label
Private m_fltCondTitleLbl As MSForms.Label
Private m_fltOp1Bg As MSForms.Label
Private m_fltOp1Txt As MSForms.Label
Private m_fltOp1Arr As MSForms.Label
Private m_fltAndBg As MSForms.Label
Private m_fltAndTxt As MSForms.Label
Private m_fltOrBg As MSForms.Label
Private m_fltOrTxt As MSForms.Label
Private m_fltOp2Bg As MSForms.Label
Private m_fltOp2Txt As MSForms.Label
Private m_fltOp2Arr As MSForms.Label
Private m_fltHoverCondHit As Long        ' -1=none, 1=Op1, 2=And, 3=Or, 4=Op2
Private m_fltOpSelBand As MSForms.Label
Private m_fltOpHoverBand As MSForms.Label
Private m_fltOpItemTxt(0 To FLT_OP_MAX_ITEMS - 1) As MSForms.Label
Private m_fltOpItemCode(0 To FLT_OP_MAX_ITEMS - 1) As CondOpCode
Private m_fltOpItemCount As Long
Private m_fltOpMenuTarget As Long        ' 0=closed, 1=Op1, 2=Op2
Private m_fltOpHoverIdx As Long
Private m_fltDataKind As ColFilterDataKind
Private m_fltDraftOp1 As CondOpCode
Private m_fltDraftJoinOr As Boolean
Private m_fltDraftOp2 As CondOpCode
Private m_fltDropAnchorX As Single
Private m_fltDropAnchorY As Single
Private m_fltDropWidth As Single
Private m_fltDropBtnBg(0 To 2) As MSForms.Label
Private m_fltDropBtnTxt(0 To 2) As MSForms.Label
Private m_fltDropBtnLeft(0 To 2) As Single
Private m_fltDropBtnW(0 To 2) As Single
Private m_fltDropBuilt As Boolean
Private m_fltDropCondBuilt As Boolean
Private m_fltDropOpen As Boolean
Private m_fltDropCol As Long
Private m_fltDropItemH As Single
Private m_fltDropKeys() As String
Private m_fltDropLabels() As String
Private m_fltDropChecked() As Boolean
Private m_fltDropTotalItems As Long
Private m_fltDropVisMap() As Long
Private m_fltDropVisCount As Long
Private m_fltDropHoverVis As Long
Private m_fltDropHoverBtn As Long
Private m_suppressFltSearch As Boolean
Private m_fltDropMode As DropPopupMode
Private m_pickSelVisIdx As Long
Private m_pickUserNavigated As Boolean
Private m_suppressInputChange As Boolean
Private m_inFltDropScrollSync As Boolean

' Lazy Right-Click Context Menu chrome & state (0 controls allocated at Init unless right-clicked)
Private m_enableContextMenu As Boolean
Private m_ctxMenuBuilt As Boolean
Private m_ctxMenuOpen As Boolean
Private m_ctxIsHeader As Boolean
Private m_ctxViewRow As Long
Private m_ctxCol As Long
Private m_ctxHoverIdx As Long
Private m_ctxItemCount As Long
Private m_ctxItems(0 To CTX_MENU_MAX_ITEMS - 1) As ContextMenuEntry
Private m_ctxHoverBand As MSForms.Label
Private m_ctxSepLines(0 To CTX_MENU_MAX_ITEMS - 1) As MSForms.Label
Private m_ctxItemLbls(0 To CTX_MENU_MAX_ITEMS - 1) As MSForms.Label
Private m_ctxShortLbls(0 To CTX_MENU_MAX_ITEMS - 1) As MSForms.Label
Private m_ctxZOrderDirty As Boolean

' Lazy Host-Independent Inline Color Picker Popup (0 controls allocated at Init unless opened)
Private m_clrPickBuilt As Boolean
Private m_clrPickOpen As Boolean
Private m_clrPickViewRow As Long
Private m_clrPickCol As Long
Private m_clrHoverIdx As Long
Private m_clrHoverApply As Boolean
Private m_suppressClrHex As Boolean
Private m_clrPalette(0 To CLR_PICK_COUNT - 1) As Long
Private m_clrSwatches(0 To CLR_PICK_COUNT - 1) As MSForms.Label
Private m_clrHoverBox As MSForms.Label
Private m_clrPreviewBox As MSForms.Label
Private m_clrApplyBg As MSForms.Label
Private m_clrApplyTxt As MSForms.Label

Private m_pool() As PoolRowSlot
Private m_poolCount As Long

'===============================================================================
' Data, View Projection, Selection & Style Storage
'===============================================================================
Private m_data() As Variant          ' Stored as (0 To ColCap - 1, 0 To RowCap - 1) for O(1) ReDim Preserve on rows
Private m_totalRows As Long
Private m_rowCap As Long
Private m_colCount As Long
Private m_colCap As Long

Private m_cols() As ColumnSpec
Private m_viewMap() As Long          ' (0 To m_viewCount - 1) -> SourceRow
Private m_viewCount As Long

Private m_selected() As Boolean      ' (0 To m_rowCap - 1) indexed by SourceRow
Private m_selectedSourceCount As Long
Private m_rowStyles() As StyleFlags  ' (0 To m_rowCap - 1) indexed by SourceRow
Private m_hasRowStyles As Boolean

Private m_cellStyles() As CellStyleEntry
Private m_cellStyleCount As Long
Private m_cellStyleCap As Long

Private m_sortRules() As SortRule
Private m_sortCount As Long
Private m_globalFilter As String

' Fast search & incremental filter narrowing state
Private m_rowSearchCache() As String
Private m_rowSearchValid() As Boolean
Private m_searchCacheAllocated As Boolean
Private m_searchRowCap As Long
Private m_searchPartsBuf() As String
Private m_searchPartsCap As Long
Private m_prevGlobalLower As String
Private m_colFilterRev As Long
Private m_prevColFilterRev As Long
Private m_canNarrowPrev As Boolean

' Lazy per-cell formatted string & badge cache (eliminates Format$/ParseBadgeValue during scrolling!)
Private m_dispText() As String
Private m_dispState() As Byte        ' 0 = cold, 1 = formatted, 2 = formatted with badge swatch
Private m_dispBadgeColor() As Long
Private m_dispCacheAllocated As Boolean
Private m_dispCacheCols As Long
Private m_dispCacheRowCap As Long

' Pre-extracted primary sort key buffers (avoids VarType/vbTextCompare in O(N log N) MergeSort!)
Private m_sortPrimaryKind() As Byte      ' 0 = Numeric/Date, 1 = Lowercase String/Error, 2 = Boolean, 3 = Blank
Private m_sortPrimaryNum() As Double
Private m_sortPrimaryStr() As String
Private m_sortPrimaryHasStr As Boolean
Private m_sortPrimaryDir As Long

' Bounded cell-edit Undo / Redo ring buffer (lazily allocated on first edit)
Private m_undoRing() As UndoBatch
Private m_undoAlloc As Boolean
Private m_undoHead As Long
Private m_undoCount As Long
Private m_redoCount As Long
Private m_undoRev As Long
Private m_curUndoItems() As UndoCellEntry
Private m_curUndoCount As Long
Private m_curUndoCap As Long
Private m_curUndoAnchorSrc As Long
Private m_curUndoAnchorCol As Long

'===============================================================================
' Appearance, Geometry & Interaction State
'===============================================================================
Private m_pxToPtX As Single
Private m_pxToPtY As Single
Private m_ptToPxX As Double
Private m_ptToPxY As Double
Private m_linePtX As Single
Private m_linePtY As Single

Private m_updateDepth As Long
Private m_dirtyData As Boolean
Private m_dirtyLayout As Boolean
Private m_dirtyViewport As Boolean
Private m_dirtyFilterEvent As Boolean
Private m_hasTrackedActiveSrc As Boolean
Private m_trackedActiveSrc As Long

Private m_showToolbar As Boolean
Private m_toolbarItems As lbToolbarItems
Private m_toolbarHeight As Single
Private m_showHeaders As Boolean
Private m_showRowSelector As Boolean
Private m_showFilters As Boolean
Private m_showFooter As Boolean
Private m_allowColResize As Boolean
Private m_frozenColumns As Long
Private m_frozenWidthPt As Single
Private m_scrollColsWidthPt As Single
Private m_freezeLineColor As Long
Private m_gridLines As lbGridLines
Private m_emptyText As String

Private m_backColor As Long
Private m_altRowColor As Long
Private m_useAltRowColor As Boolean
Private m_foreColor As Long
Private m_headerBackColor As Long
Private m_headerForeColor As Long
Private m_gridLineColor As Long
Private m_selectionColor As Long
Private m_selectionForeColor As Long
Private m_hoverColor As Long
Private m_useHoverColor As Boolean
Private m_footerBackColor As Long
Private m_footerForeColor As Long

Private m_fontName As String
Private m_fontSize As Single
Private m_fontBold As Boolean
Private m_fontItalic As Boolean
Private m_fontUnderline As Boolean
Private m_fontStrikethrough As Boolean
Private m_suppressFontEvent As Boolean

Private m_padLeft As Single
Private m_padTop As Single
Private m_padRight As Single
Private m_padBottom As Single

Private m_autoRowHeight As Boolean
Private m_measuredTextHeight As Single
Private m_rowHeight As Single
Private m_headerHeight As Single
Private m_footerHeight As Single

Private m_multiSelect As MSForms.fmMultiSelect
Private m_boundColumn As Long        ' 0-based (-1 returns ListIndex)
Private m_textColumn As Long         ' 0-based (-1 uses first visible column)
Private m_activeViewRow As Long      ' -1 when none (Excel anchor row during Shift range)
Private m_activeCol As Long          ' 0-based active column (Excel anchor col during Shift range)
Private m_anchorViewRow As Long      ' Shift-selection anchor row
Private m_anchorCol As Long          ' Shift-selection anchor col
Private m_focusViewRow As Long       ' Moving corner row of contiguous 2D cell range
Private m_focusCol As Long           ' Moving corner col of contiguous 2D cell range
Private m_hasCellSelection As Boolean
Private m_selRow1 As Long
Private m_selRow2 As Long
Private m_selCol1 As Long
Private m_selCol2 As Long
Private m_hoverViewRow As Long       ' -1 when none
Private m_hoverGutterRow As Long     ' -1 when none
Private m_hoverCorner As Boolean

Private m_enabled As Boolean
Private m_locked As Boolean
Private m_tag As String

Private m_scaledScrollMode As Boolean
Private m_topViewRow As Long
Private m_inScrollSync As Boolean
Private m_tier2ScrollCarry As Single
Private m_fltDropScrollCarry As Single

' Pre-cached viewport & static scroll-canvas metrics (avoids COM InsideWidth/ScrollHeight GETs on scroll)
Private m_bodyInW As Single
Private m_bodyInH As Single
Private m_maxScrollLeft As Single
Private m_maxScrollTop As Single
Private m_canvasWidthPt As Single
Private m_canvasHeightPt As Single
Private m_hasHeaderPane As Boolean
Private m_hasLeftBodyPane As Boolean
Private m_renderedFirstRow As Long
Private m_renderedLastRow As Long
Private m_renderedTier2Top As Single
Private m_renderedScrollBandW As Single
Private m_usedSlotStamp() As Long
Private m_usedSlotStampCap As Long
Private m_renderStamp As Long
Private m_lastHoverPane As Byte
Private m_lastHoverX As Single
Private m_lastHoverY As Single
Private m_gutterWidthPt As Single
Private m_hasFrozenDataCols As Boolean
Private m_cellTextOffsetY As Single
Private m_horzLineOffsetY As Single
Private m_badgeBoxSzPt As Single
Private m_badgeBoxOffsetY As Single
Private m_chkOffsetY As Single
Private m_chkFontSzPt As Single
Private m_chkGlyphStr As String
Private m_barHPt As Single
Private m_barOffsetY As Single
Private m_swatchHPt As Single
Private m_swatchOffsetY As Single
Private m_hBoxHeightPt As Single
Private m_cellLabelHeightPt As Single
Private m_anchorBgValid As Boolean
Private m_anchorBgSrcRow As Long
Private m_anchorBgViewRow As Long
Private m_anchorBgCol As Long
Private m_anchorBgColor As Long
Private m_gutterRightCache As PoolRectCache
Private m_gutterBaseCache As PoolRectCache
Private m_gutterHoverCache As PoolRectCache
Private m_gutterSpanCache As PoolRectCache
Private m_frzHoverCache As PoolRectCache
Private m_hoverCache As PoolRectCache
Private m_frzSelRangeCache As PoolRectCache
Private m_selRangeCache As PoolRectCache
Private m_frzActCellBgCache As PoolRectCache
Private m_actCellBgCache As PoolRectCache
Private m_frzBotGridCache As PoolRectCache
Private m_botGridCache As PoolRectCache
Private m_rightMaskCache As PoolRectCache
Private m_frzActRowCache As PoolRectCache
Private m_actRowCache As PoolRectCache
Private m_frzActBoxCache As PoolRectCache
Private m_actBoxCache As PoolRectCache
Private m_cornerLastBg As Long
Private m_cornerLastFg As Long

' Header resize drag state
Private m_isResizingCol As Boolean
Private m_resizeColIndex As Long
Private m_resizeStartX As Single
Private m_resizeStartWidth As Single

' Body drag-selection state
Private m_isMouseDragging As Boolean
Private m_dragInGutter As Boolean
Private m_lastDownInGutter As Boolean
Private m_lastDownValidCell As Boolean
Private m_openingInputBox As Boolean
Private m_inputState As InputModeState

'===============================================================================
' Class Initialize & Terminate
'===============================================================================
Private Sub Class_Initialize()
    InitDPI
    m_colCount = 1
    m_colCap = 1
    ReDim m_cols(0 To 0)
    InitDefaultColumn 0
    '
    m_showToolbar = True
    m_toolbarItems = lbToolAll
    m_hoverToolIdx = -1
    m_hoverFilterBtnCol = -1
    m_showHeaders = True
    m_showRowSelector = True
    m_showFilters = True
    m_showFooter = False
    m_allowColResize = True
    m_gridLines = lbGridHorizontal
    m_emptyText = "No items to display"
    '
    ' Clean modern neutral palette
    m_backColor = RGB(255, 255, 255)
    m_altRowColor = RGB(248, 250, 252)
    m_useAltRowColor = True
    m_foreColor = RGB(30, 41, 59)
    m_headerBackColor = RGB(241, 245, 249)
    m_headerForeColor = RGB(51, 65, 85)
    m_gridLineColor = RGB(226, 232, 240)
    m_freezeLineColor = RGB(148, 163, 184)
    m_selectionColor = RGB(37, 99, 235)
    m_selectionForeColor = RGB(255, 255, 255)
    m_hoverColor = RGB(239, 246, 255)
    m_useHoverColor = True
    m_footerBackColor = RGB(248, 250, 252)
    m_footerForeColor = RGB(100, 116, 139)
    '
    m_fontName = "Segoe UI"
    m_fontSize = 9!
    #If Mac Then
    #Else
        Set m_font = New stdole.StdFont
        m_suppressFontEvent = True
        m_font.Name = m_fontName
        m_font.Size = m_fontSize
        m_suppressFontEvent = False
    #End If
    '
    m_padLeft = SnapX(4.5!)
    m_padRight = SnapX(4.5!)
    m_padTop = SnapY(2.25!)
    m_padBottom = SnapY(2.25!)
    '
    m_autoRowHeight = True
    m_measuredTextHeight = SnapY(12!)
    m_toolbarHeight = SnapY(27.75!)
    m_rowHeight = SnapY(18!)
    m_headerHeight = SnapY(21!)
    m_summaryHeight = SnapY(19.5!)
    m_footerHeight = SnapY(18!)
    '
    m_multiSelect = fmMultiSelectExtended
    m_boundColumn = 0
    m_textColumn = -1
    m_activeViewRow = -1
    m_activeCol = 0
    m_anchorViewRow = -1
    m_anchorCol = 0
    m_focusViewRow = -1
    m_focusCol = 0
    m_hasCellSelection = False
    m_selRow1 = -1
    m_selRow2 = -1
    m_selCol1 = -1
    m_selCol2 = -1
    m_hoverViewRow = -1
    m_hoverGutterRow = -1
    m_hoverCorner = False
    m_renderedFirstRow = -1
    m_renderedLastRow = -1
    ResetOverlayRectCaches
    m_cornerLastBg = -1
    m_cornerLastFg = -1
    m_fltDropCol = -1
    m_fltDropHoverVis = -1
    m_fltDropHoverBtn = -1
    m_fltHoverTab = -1
    m_fltHoverCondHit = -1
    m_fltOpHoverIdx = -1
    m_pickSelVisIdx = -1
    m_ctxHoverIdx = -1
    m_clrHoverIdx = -1
    m_enableContextMenu = True
    m_enabled = True
    m_locked = False
End Sub

Private Sub Class_Terminate()
    DestroyInputBox
    Erase m_pool
    Erase m_frzHeaderDividers
    Erase m_headerDividers
    Erase m_frzVertGridLines
    Erase m_vertGridLines
    Erase m_summaryLabels
    Erase m_frzSummaryDividers
    Erase m_summaryDividers
    Erase m_ctxSepLines
    Erase m_ctxItemLbls
    Erase m_ctxShortLbls
    Erase m_clrSwatches
    Set m_clrPickOverlay = Nothing
    Set m_clrHexBox = Nothing
    Set m_clrPickFrame = Nothing
    Set m_ctxMenuOverlay = Nothing
    Set m_ctxMenuFrame = Nothing
    Set m_frozenSummaryOverlay = Nothing
    Set m_summaryOverlay = Nothing
    Set m_frozenSummaryFrame = Nothing
    Set m_summaryFrame = Nothing
    Set m_fltOpMenuOverlay = Nothing
    Set m_fltOpMenuFrame = Nothing
    Set m_fltVal2Box = Nothing
    Set m_fltVal1Box = Nothing
    Set m_fltDropCondOverlay = Nothing
    Set m_fltDropCondFrame = Nothing
    Set m_fltDropBotOverlay = Nothing
    Set m_fltDropListOverlay = Nothing
    Set m_fltDropListFrame = Nothing
    Set m_fltDropTopOverlay = Nothing
    Set m_fltDropSearch = Nothing
    Set m_fltDropTopFrame = Nothing
    Set m_fltDropBotFrame = Nothing
    Set m_searchClearHit = Nothing
    Set m_searchIconHit = Nothing
    Set m_searchBox = Nothing
    Set m_searchFrame = Nothing
    Set m_toolbarOverlay = Nothing
    Set m_toolbarFrame = Nothing
    Set m_focusSink = Nothing
    Set m_frozenBodyOverlay = Nothing
    Set m_bodyOverlay = Nothing
    Set m_frozenHeaderOverlay = Nothing
    Set m_headerOverlay = Nothing
    Set m_frozenBodyFrame = Nothing
    Set m_bodyFrame = Nothing
    Set m_frozenHeaderFrame = Nothing
    Set m_headerFrame = Nothing
    Set m_hostFrame = Nothing
    #If Mac Then
    #Else
        Set m_font = Nothing
    #End If
End Sub

'===============================================================================
' Lifecycle & Batching
'===============================================================================
Friend Function AllocInstancePrefix() As String
    m_nextInstId = m_nextInstId + 1
    AllocInstancePrefix = "clb" & CStr(m_nextInstId) & "_"
End Function

Public Function Init(ByVal HostFrame As MSForms.Frame) As CustomListBox
    If HostFrame Is Nothing Then
        Err.Raise 91, TypeName(Me) & ".Init", "HostFrame cannot be Nothing."
    End If
    If Me Is CustomListBox Then
        Dim inst As New CustomListBox
        Set Init = inst.Init(HostFrame)
        Exit Function
    End If
    '
    If LenB(m_ctlPrefix) = 0 Then m_ctlPrefix = CustomListBox.AllocInstancePrefix()
    If m_isInitialized And Not m_hostFrame Is Nothing Then
        If Not m_hostFrame Is HostFrame Then
            Dim oldRm As Long
            On Error Resume Next
            For oldRm = m_hostFrame.Controls.Count - 1 To 0 Step -1
                m_hostFrame.Controls.Remove oldRm
            Next oldRm
            On Error GoTo 0
        End If
    End If
    Dim rc As Long
    For rc = 0 To m_colCount - 1
        m_cols(rc).Revealed = False
    Next rc
    Set m_hostFrame = HostFrame
    BuildChrome
    m_isInitialized = True
    SyncSearchBoxText
    RecalcRowHeightFromFont
    AutoDistributeZeroWidths
    RebuildProjection
    UpdateLayout
    RefreshAll
    m_dirtyData = False
    m_dirtyLayout = False
    m_dirtyViewport = False
    m_dirtyFilterEvent = False
    m_hasTrackedActiveSrc = False
    Set Init = Me
End Function

Public Function Create(ByVal Container As Object _
                     , ByVal LeftPt As Single _
                     , ByVal TopPt As Single _
                     , ByVal WidthPt As Single _
                     , ByVal HeightPt As Single) As CustomListBox
    If Container Is Nothing Then
        Err.Raise 91, TypeName(Me) & ".Create", "Container cannot be Nothing."
    End If
    If Me Is CustomListBox Then
        Dim inst As New CustomListBox
        Set Create = inst.Create(Container, LeftPt, TopPt, WidthPt, HeightPt)
        Exit Function
    End If
    '
    Dim host As MSForms.Frame
    Set host = Container.Controls.Add(PROG_FRAME, , True)
    With host
        .Left = SnapX(LeftPt)
        .Top = SnapY(TopPt)
        .Width = SnapX(WidthPt)
        .Height = SnapY(HeightPt)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(203, 213, 225)
        .SpecialEffect = fmSpecialEffectFlat
    End With
    Set Create = Me.Init(host)
End Function

Public Property Get HostFrame() As MSForms.Frame
    Set HostFrame = m_hostFrame
End Property

Public Property Get BodyFrame() As MSForms.Frame
    Set BodyFrame = m_bodyFrame
End Property

Public Property Get FrozenBodyFrame() As MSForms.Frame
    Set FrozenBodyFrame = m_frozenBodyFrame
End Property

Public Sub BeginUpdate()
    m_updateDepth = m_updateDepth + 1
End Sub

Public Sub EndUpdate()
    If m_updateDepth <= 0 Then Exit Sub
    m_updateDepth = m_updateDepth - 1
    If m_updateDepth = 0 And m_isInitialized Then
        Dim hadData As Boolean: hadData = m_dirtyData
        Dim hadLayout As Boolean: hadLayout = m_dirtyLayout
        Dim hadViewport As Boolean: hadViewport = m_dirtyViewport
        Dim hadFilterEvt As Boolean: hadFilterEvt = m_dirtyFilterEvent
        m_dirtyLayout = False
        m_dirtyViewport = False
        m_dirtyFilterEvent = False
        If m_dirtyData Then EnsureProjectionCurrent
        If hadLayout Then UpdateLayout
        If hadViewport Or hadLayout Or hadData Then RefreshAll
        If hadFilterEvt Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
    End If
End Sub

Public Sub Refresh()
    If Not m_isInitialized Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    m_dirtyData = False
    m_dirtyLayout = False
    m_dirtyViewport = False
    m_hasTrackedActiveSrc = False
    RebuildProjection
    UpdateLayout
    RefreshAll
End Sub

Public Sub SetFocus()
    If Not m_isInitialized Or Not m_enabled Then Exit Sub
    SetSearchFocused False
    On Error Resume Next
    m_focusSink.SetFocus
    On Error GoTo 0
End Sub

Public Property Get IsEditing() As Boolean
    IsEditing = m_inputState.Active
End Property

' Call from the host UserForm's Frame_Exit (and optionally UserForm_MouseDown)
' to commit/close active cell or filter edits, unfocus search, clear hover state, and end drags.
Public Sub OnHostExit(Optional ByVal CommitChanges As Boolean = True)
    If Not m_isInitialized Then Exit Sub
    If m_inputState.Active Then CancelActiveInput CommitChanges
    CloseAllPopups
    SetSearchFocused False
    m_isResizingCol = False
    m_isMouseDragging = False
    m_dragInGutter = False
    m_lastDownInGutter = False
    m_lastDownValidCell = False
    If Not m_frozenHeaderOverlay Is Nothing Then
        If m_frozenHeaderOverlay.MousePointer <> fmMousePointerDefault Then
            m_frozenHeaderOverlay.MousePointer = fmMousePointerDefault
        End If
    End If
    If Not m_headerOverlay Is Nothing Then
        If m_headerOverlay.MousePointer <> fmMousePointerDefault Then
            m_headerOverlay.MousePointer = fmMousePointerDefault
        End If
    End If
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverToolbarItem -1
    SetHoverFilterBtn -1
End Sub

Public Sub FocusSearch()
    If Not m_isInitialized Or Not m_enabled Then Exit Sub
    If Not m_showToolbar Or (m_toolbarItems And lbToolSearch) = 0 Then Exit Sub
    If m_searchFrame Is Nothing Then Exit Sub
    If Not m_searchFrame.Visible Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    On Error Resume Next
    m_hostFrame.SetFocus
    m_searchFrame.SetFocus
    With m_searchBox
        .SelStart = 0
        .SelLength = Len(.Value)
        .SetFocus
    End With
    On Error GoTo 0
    SetSearchFocused True
End Sub

Public Sub ExitEditMode(Optional ByVal CommitChanges As Boolean = True)
    If m_inputState.Active Then CancelActiveInput CommitChanges
End Sub

'===============================================================================
' Data Loading & Familiar ListBox API (0-based Row & Col, Long indices)
'===============================================================================
Public Property Get ListCount() As Long
    EnsureProjectionCurrent
    ListCount = m_viewCount
End Property

Public Property Get TotalRowCount() As Long
    TotalRowCount = m_totalRows
End Property

Public Property Get List(Optional ByVal pvargRow As Variant, Optional ByVal pvargCol As Variant) As Variant
    EnsureProjectionCurrent
    If IsMissing(pvargRow) Or IsNull(pvargRow) Then
        If Not (IsMissing(pvargCol) Or IsNull(pvargCol)) Then
            Err.Raise 381, TypeName(Me) & ".List", "Invalid property array index."
        End If
        If m_viewCount = 0 Then
            List = Null
            Exit Property
        End If
        Dim outArr() As Variant
        Dim r As Long, c As Long, srcRow As Long
        ReDim outArr(0 To m_viewCount - 1, 0 To m_colCount - 1)
        For r = 0 To m_viewCount - 1
            srcRow = m_viewMap(r)
            For c = 0 To m_colCount - 1
                outArr(r, c) = m_data(c, srcRow)
            Next c
        Next r
        List = outArr
        Exit Property
    End If
    '
    Dim vRow As Long: vRow = ValidateViewRow(pvargRow, "List")
    Dim colIdx As Long
    If IsMissing(pvargCol) Or IsNull(pvargCol) Then
        colIdx = 0
    Else
        colIdx = ValidateColIndex(pvargCol, "List", True)
        If colIdx = -1 Then
            List = vRow
            Exit Property
        End If
    End If
    List = m_data(colIdx, m_viewMap(vRow))
End Property

Public Property Let List(Optional ByVal pvargRow As Variant, Optional ByVal pvargCol As Variant, ByVal Value As Variant)
    If IsMissing(pvargRow) Or IsNull(pvargRow) Then
        If Not (IsMissing(pvargCol) Or IsNull(pvargCol)) Then
            Err.Raise 381, TypeName(Me) & ".List", "Invalid property array index."
        End If
        LoadArray Value, False
        Exit Property
    End If
    '
    EnsureProjectionCurrent
    Dim vRow As Long: vRow = ValidateViewRow(pvargRow, "List")
    Dim colIdx As Long
    If IsMissing(pvargCol) Or IsNull(pvargCol) Then
        colIdx = 0
    Else
        colIdx = ValidateColIndex(pvargCol, "List", False)
    End If
    '
    Dim prevVal As Variant
    If m_updateDepth = 0 Then prevVal = Me.Value
    If colIdx >= m_colCount Then Me.ColumnCount = colIdx + 1
    Dim rebuildList As Boolean: rebuildList = NeedsProjectionRebuildForCol(colIdx)
    If m_inputState.Active Then
        If rebuildList Or (m_inputState.ViewRow = vRow And m_inputState.Col = colIdx) Then
            CancelActiveInput False
            EnsureProjectionCurrent
            If vRow >= m_viewCount Then Exit Property
        End If
    End If
    If rebuildList Then CaptureTrackedActiveSrc
    Dim srcRow As Long: srcRow = m_viewMap(vRow)
    m_data(colIdx, srcRow) = Value
    If m_undoAlloc Then PruneCellFromUndoHistory srcRow, colIdx
    m_cols(colIdx).StatsValid = False
    InvalidateCellDisplayAndSearch srcRow, colIdx
    '
    Dim prevViewL As Long: prevViewL = m_viewCount
    InvalidatePoolBindings
    RequestRefresh DataChanged:=rebuildList, LayoutChanged:=rebuildList
    If rebuildList Then
        If m_updateDepth = 0 Then
            If m_viewCount <> prevViewL Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Else
            m_dirtyFilterEvent = True
        End If
    End If
    If m_updateDepth = 0 Then
        If Not VariantsEqual(prevVal, Me.Value) Then RaiseEvent Change
    End If
End Property

Public Property Get SourceList(ByVal SourceRow As Long, ByVal Col As Long) As Variant
    If SourceRow < 0 Or SourceRow >= m_totalRows Then
        Err.Raise 381, TypeName(Me) & ".SourceList", "SourceRow out of range."
    End If
    If Col < 0 Or Col >= m_colCount Then
        Err.Raise 381, TypeName(Me) & ".SourceList", "Col out of range."
    End If
    SourceList = m_data(Col, SourceRow)
End Property

Public Property Let SourceList(ByVal SourceRow As Long, ByVal Col As Long, ByVal Value As Variant)
    If SourceRow < 0 Or SourceRow >= m_totalRows Then
        Err.Raise 381, TypeName(Me) & ".SourceList", "SourceRow out of range."
    End If
    If Col < 0 Then Err.Raise 381, TypeName(Me) & ".SourceList", "Col out of range."
    Dim prevVal As Variant
    If m_updateDepth = 0 Then prevVal = Me.Value
    If Col >= m_colCount Then Me.ColumnCount = Col + 1
    Dim rebuildSrc As Boolean: rebuildSrc = NeedsProjectionRebuildForCol(Col)
    If m_inputState.Active Then
        If rebuildSrc Or (m_inputState.SourceRow = SourceRow And m_inputState.Col = Col) Then
            CancelActiveInput False
        End If
    End If
    If rebuildSrc Then CaptureTrackedActiveSrc
    m_data(Col, SourceRow) = Value
    If m_undoAlloc Then PruneCellFromUndoHistory SourceRow, Col
    m_cols(Col).StatsValid = False
    InvalidateCellDisplayAndSearch SourceRow, Col
    Dim prevViewS As Long: prevViewS = m_viewCount
    InvalidatePoolBindings
    RequestRefresh DataChanged:=rebuildSrc, LayoutChanged:=rebuildSrc
    If rebuildSrc Then
        If m_updateDepth = 0 Then
            If m_viewCount <> prevViewS Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Else
            m_dirtyFilterEvent = True
        End If
    End If
    If m_updateDepth = 0 Then
        If Not VariantsEqual(prevVal, Me.Value) Then RaiseEvent Change
    End If
End Property

Public Sub LoadArray(ByRef Data As Variant, Optional ByVal HasHeaders As Boolean = False)
    If Not IsArray(Data) Then
        Err.Raise 5, TypeName(Me) & ".LoadArray", "Expected a 1D or 2D array."
    End If
    '
    Dim dims As Long: dims = ArrayDimensions(Data)
    If dims < 1 Or dims > 2 Then
        Err.Raise 5, TypeName(Me) & ".LoadArray", "Only 1D or 2D arrays are supported."
    End If
    '
    Me.BeginUpdate
    On Error GoTo LoadArrFail
    If m_inputState.Active Then CancelActiveInput False
    Me.Clear KeepColumns:=True
    '
    Dim rLow As Long, rHigh As Long, cLow As Long, cHigh As Long
    Dim startRow As Long, nRows As Long, nCols As Long
    Dim r As Long, c As Long
    '
    If dims = 1 Then
        rLow = LBound(Data, 1): rHigh = UBound(Data, 1)
        If rHigh < rLow Then GoTo LoadArrDone
        startRow = rLow
        If HasHeaders Then
            Me.ColumnCount = 1
            m_cols(0).Header = VariantToHeaderString(Data(rLow))
            startRow = rLow + 1
        End If
        nRows = rHigh - startRow + 1
        If nRows > 0 Then
            EnsureDataCapacity nRows, m_colCount
            m_totalRows = nRows
            For r = 0 To nRows - 1
                m_data(0, r) = Data(startRow + r)
            Next r
        End If
    Else
        rLow = LBound(Data, 1): rHigh = UBound(Data, 1)
        cLow = LBound(Data, 2): cHigh = UBound(Data, 2)
        If rHigh < rLow Or cHigh < cLow Then GoTo LoadArrDone
        nCols = cHigh - cLow + 1
        If nCols > m_colCount Then Me.ColumnCount = nCols
        startRow = rLow
        If HasHeaders Then
            For c = 0 To nCols - 1
                m_cols(c).Header = VariantToHeaderString(Data(rLow, cLow + c))
            Next c
            startRow = rLow + 1
        End If
        nRows = rHigh - startRow + 1
        If nRows > 0 Then
            EnsureDataCapacity nRows, m_colCount
            m_totalRows = nRows
            For r = 0 To nRows - 1
                For c = 0 To nCols - 1
                    m_data(c, r) = Data(startRow + r, cLow + c)
                Next c
            Next r
        End If
    End If
    '
    InvalidateAllColumnStats
    InvalidateAllSearchCache
    m_dirtyData = True
    m_dirtyLayout = True
LoadArrDone:
    Me.EndUpdate
    Exit Sub
LoadArrFail:
    Dim laErrNum As Long: laErrNum = Err.Number
    Dim laErrSrc As String: laErrSrc = Err.Source
    Dim laErrDesc As String: laErrDesc = Err.Description
    Me.EndUpdate
    Err.Raise laErrNum, laErrSrc, laErrDesc
End Sub

' Late-bound loader for Excel.Range (host-independent pure VBA)
Public Sub BindRange(ByVal SourceRange As Object _
                   , Optional ByVal HasHeaders As Boolean = True _
                   , Optional ByVal CopyFormats As Boolean = True)
    If SourceRange Is Nothing Then
        Err.Raise 91, TypeName(Me) & ".BindRange", "SourceRange cannot be Nothing."
    End If
    '
    Dim totalR As Long: totalR = CLng(SourceRange.Rows.Count)
    Dim totalC As Long: totalC = CLng(SourceRange.Columns.Count)
    If totalR <= 0 Or totalC <= 0 Then Exit Sub
    '
    Me.BeginUpdate
    On Error GoTo BindRngFail
    Me.Clear KeepColumns:=False
    Me.ColumnCount = totalC
    '
    Dim rawVals As Variant
    If totalR = 1 And totalC = 1 Then
        Dim singleArr(1 To 1, 1 To 1) As Variant
        singleArr(1, 1) = SourceRange.Value
        rawVals = singleArr
    Else
        ' Use .Value to preserve Date/Currency types where appropriate
        rawVals = SourceRange.Value
    End If
    '
    Dim c As Long
    If CopyFormats Then
        Dim sampleRow As Long: sampleRow = IIf(HasHeaders And totalR > 1, 2, 1)
        Dim srcColW As Single, nf As Variant, cleanNf As String, ha As Long
        On Error Resume Next
        For c = 1 To totalC
            srcColW = 0!
            Err.Clear
            srcColW = CSng(SourceRange.Columns(c).Width)
            If Err.Number = 0 Then
                If srcColW <= 0.1! Then
                    m_cols(c - 1).Width = 0!
                    m_cols(c - 1).Visible = False
                Else
                    m_cols(c - 1).Width = SnapX(srcColW + 8!)
                    m_cols(c - 1).Visible = True
                End If
            End If
            '
            nf = Empty
            Err.Clear
            nf = SourceRange.Cells(sampleRow, c).NumberFormat
            If Err.Number = 0 And VarType(nf) = vbString Then
                cleanNf = SanitizeExcelFormat(CStr(nf))
                If LenB(cleanNf) > 0 Then m_cols(c - 1).NumberFormat = cleanNf
            End If
            '
            ha = 0
            Err.Clear
            ha = CLng(SourceRange.Cells(sampleRow, c).HorizontalAlignment)
            ' xlRight = -4152, xlCenter = -4108
            If Err.Number = 0 Then
                If ha = -4152 Then
                    m_cols(c - 1).Align = fmTextAlignRight
                ElseIf ha = -4108 Then
                    m_cols(c - 1).Align = fmTextAlignCenter
                End If
            End If
        Next c
        On Error GoTo BindRngFail
        If m_colCount > 0 And Not m_cols(0).Visible Then SanitizeHiddenColumn 0
    End If
    '
    LoadArray rawVals, HasHeaders
    Me.EndUpdate
    Exit Sub
BindRngFail:
    Dim brErrNum As Long: brErrNum = Err.Number
    Dim brErrSrc As String: brErrSrc = Err.Source
    Dim brErrDesc As String: brErrDesc = Err.Description
    Me.EndUpdate
    Err.Raise brErrNum, brErrSrc, brErrDesc
End Sub

' Late-bound loader for Excel.ListObject (handles empty DataBodyRange and ignores Totals Row!)
Public Sub BindListObject(ByVal TableObject As Object, Optional ByVal CopyFormats As Boolean = True)
    If TableObject Is Nothing Then
        Err.Raise 91, TypeName(Me) & ".BindListObject", "TableObject cannot be Nothing."
    End If
    '
    Dim hdrRng As Object: Set hdrRng = TableObject.HeaderRowRange
    Dim bodyRng As Object: Set bodyRng = TableObject.DataBodyRange
    '
    If Not bodyRng Is Nothing Then
        Me.BeginUpdate
        On Error GoTo BindLoFail
        BindRange bodyRng, HasHeaders:=False, CopyFormats:=CopyFormats
        If Not hdrRng Is Nothing Then
            Dim hCount As Long: hCount = CLng(hdrRng.Columns.Count)
            Dim hc As Long
            For hc = 1 To MinLng(hCount, m_colCount)
                m_cols(hc - 1).Header = VariantToHeaderString(hdrRng.Cells(1, hc).Value)
            Next hc
        End If
        Me.EndUpdate
    ElseIf Not hdrRng Is Nothing Then
        Me.BeginUpdate
        On Error GoTo BindLoFail
        Me.Clear KeepColumns:=False
        Dim totalCols As Long: totalCols = CLng(hdrRng.Columns.Count)
        Me.ColumnCount = totalCols
        Dim k As Long, hw As Single
        For k = 1 To totalCols
            m_cols(k - 1).Header = VariantToHeaderString(hdrRng.Cells(1, k).Value)
            If CopyFormats Then
                hw = 0!
                On Error Resume Next
                Err.Clear
                hw = CSng(hdrRng.Columns(k).Width)
                If Err.Number = 0 Then
                    If hw <= 0.1! Then
                        m_cols(k - 1).Width = 0!: m_cols(k - 1).Visible = False
                    Else
                        m_cols(k - 1).Width = SnapX(hw + 8!): m_cols(k - 1).Visible = True
                    End If
                End If
                On Error GoTo BindLoFail
            End If
        Next k
        If m_colCount > 0 And Not m_cols(0).Visible Then SanitizeHiddenColumn 0
        Me.EndUpdate
    Else
        Me.Clear KeepColumns:=True
    End If
    Exit Sub
BindLoFail:
    Dim loErrNum As Long: loErrNum = Err.Number
    Dim loErrSrc As String: loErrSrc = Err.Source
    Dim loErrDesc As String: loErrDesc = Err.Description
    Me.EndUpdate
    Err.Raise loErrNum, loErrSrc, loErrDesc
End Sub

Public Sub AddItem(Optional ByVal ItemOrRowArray As Variant, Optional ByVal InsertSourceIndex As Long = -1)
    If m_inputState.Active Then CancelActiveInput False
    CaptureTrackedActiveSrc
    '
    Dim hasItemArg As Boolean: hasItemArg = Not IsMissing(ItemOrRowArray)
    Dim arrDims As Long, lb1 As Long, ub1 As Long, lb2 As Long, ub2 As Long, needCols As Long
    If hasItemArg And IsArray(ItemOrRowArray) Then
        arrDims = ArrayDimensions(ItemOrRowArray)
        If arrDims = 1 Then
            lb1 = LBound(ItemOrRowArray, 1): ub1 = UBound(ItemOrRowArray, 1)
            If ub1 >= lb1 Then needCols = ub1 - lb1 + 1
        ElseIf arrDims = 2 Then
            lb1 = LBound(ItemOrRowArray, 1): ub1 = UBound(ItemOrRowArray, 1)
            lb2 = LBound(ItemOrRowArray, 2): ub2 = UBound(ItemOrRowArray, 2)
            If ub1 >= lb1 And ub2 >= lb2 Then needCols = ub2 - lb2 + 1
        End If
        If needCols > m_colCount Then Me.ColumnCount = needCols
    End If
    '
    Dim newRow As Long
    Dim isAppend As Boolean: isAppend = (InsertSourceIndex < 0 Or InsertSourceIndex >= m_totalRows)
    EnsureDataCapacity m_totalRows + 1, m_colCount
    '
    If isAppend Then
        newRow = m_totalRows
    Else
        newRow = InsertSourceIndex
        Dim r As Long, c As Long
        Dim copySel As Boolean: copySel = (m_selectedSourceCount > 0)
        Dim copySty As Boolean: copySty = (m_hasRowStyles Or m_cellStyleCount > 0)
        For r = m_totalRows To newRow + 1 Step -1
            For c = 0 To m_colCount - 1
                m_data(c, r) = m_data(c, r - 1)
            Next c
            If copySel Then m_selected(r) = m_selected(r - 1)
            If copySty Then m_rowStyles(r) = m_rowStyles(r - 1)
        Next r
        For c = 0 To m_colCount - 1
            m_data(c, newRow) = Empty
        Next c
        If copySel Then m_selected(newRow) = False
        If copySty Then
            Dim emptyStyle As StyleFlags
            m_rowStyles(newRow) = emptyStyle
        End If
        ShiftCellStyleRows newRow, 1
        If m_trackedActiveSrc >= newRow Then m_trackedActiveSrc = m_trackedActiveSrc + 1
    End If
    '
    m_totalRows = m_totalRows + 1
    If isAppend Then
        m_canNarrowPrev = False
    Else
        InvalidateAllSearchCache
    End If
    '
    If hasItemArg Then
        Dim idx As Long
        If arrDims = 1 Then
            For idx = 0 To needCols - 1
                m_data(idx, newRow) = ItemOrRowArray(lb1 + idx)
                m_cols(idx).StatsValid = False
            Next idx
        ElseIf arrDims = 2 Then
            For idx = 0 To needCols - 1
                m_data(idx, newRow) = ItemOrRowArray(lb1, lb2 + idx)
                m_cols(idx).StatsValid = False
            Next idx
        ElseIf Not IsArray(ItemOrRowArray) Then
            m_data(0, newRow) = ItemOrRowArray
            m_cols(0).StatsValid = False
        End If
    End If
    '
    ClearUndoHistory
    RequestRefresh DataChanged:=True, LayoutChanged:=True
End Sub

Public Sub RemoveItem(ByVal ViewRow As Long)
    If m_inputState.Active Then CancelActiveInput False
    EnsureProjectionCurrent
    If ViewRow < 0 Or ViewRow >= m_viewCount Then
        Err.Raise 381, TypeName(Me) & ".RemoveItem", "Invalid row index."
    End If
    '
    Dim activeSrc As Long: activeSrc = ActiveSourceRow()
    Dim srcRow As Long: srcRow = m_viewMap(ViewRow)
    Dim wasSelected As Boolean: wasSelected = m_selected(srcRow)
    Dim copySel As Boolean: copySel = (m_selectedSourceCount > 0)
    Dim copySty As Boolean: copySty = (m_hasRowStyles Or m_cellStyleCount > 0)
    Dim r As Long, c As Long
    '
    For r = srcRow To m_totalRows - 2
        For c = 0 To m_colCount - 1
            m_data(c, r) = m_data(c, r + 1)
        Next c
        If copySel Then m_selected(r) = m_selected(r + 1)
        If copySty Then m_rowStyles(r) = m_rowStyles(r + 1)
    Next r
    '
    Dim lastIdx As Long: lastIdx = m_totalRows - 1
    For c = 0 To m_colCount - 1
        m_data(c, lastIdx) = Empty
    Next c
    If copySel Then m_selected(lastIdx) = False
    If wasSelected And m_selectedSourceCount > 0 Then
        m_selectedSourceCount = m_selectedSourceCount - 1
    End If
    If copySty Then
        Dim emptyStyle As StyleFlags
        m_rowStyles(lastIdx) = emptyStyle
    End If
    '
    m_totalRows = m_totalRows - 1
    ClearUndoHistory
    RemoveAndShiftCellStyles srcRow
    InvalidateAllColumnStats
    InvalidateAllSearchCache
    '
    If activeSrc = srcRow Then
        Dim fallbackView As Long: fallbackView = MinLng(ViewRow, m_viewCount - 2)
        Dim fallbackSrc As Long: fallbackSrc = -1
        If fallbackView >= 0 Then
            ' Determine surviving source row at fallbackView before rebuilding projection
            Dim candView As Long: candView = IIf(fallbackView < ViewRow, fallbackView, fallbackView + 1)
            If candView >= 0 And candView < m_viewCount Then
                fallbackSrc = m_viewMap(candView)
                If fallbackSrc > srcRow Then fallbackSrc = fallbackSrc - 1
            End If
        End If
        m_trackedActiveSrc = fallbackSrc
        m_hasTrackedActiveSrc = True
        RequestRefresh DataChanged:=True, LayoutChanged:=True
    Else
        If activeSrc > srcRow Then activeSrc = activeSrc - 1
        m_trackedActiveSrc = activeSrc
        m_hasTrackedActiveSrc = True
        RequestRefresh DataChanged:=True, LayoutChanged:=True
    End If
    If wasSelected Then RaiseEvent Change
End Sub

Public Sub Clear(Optional ByVal KeepColumns As Boolean = True)
    CancelActiveInput False
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    Erase m_data
    Erase m_viewMap
    Erase m_selected
    m_selectedSourceCount = 0
    Erase m_rowStyles
    Erase m_cellStyles
    Erase m_rowSearchCache
    Erase m_rowSearchValid
    m_searchCacheAllocated = False
    m_searchRowCap = 0
    Erase m_searchPartsBuf
    m_searchPartsCap = 0
    Erase m_dispText
    Erase m_dispState
    Erase m_dispBadgeColor
    m_dispCacheAllocated = False
    m_dispCacheCols = 0
    m_dispCacheRowCap = 0
    Erase m_sortPrimaryKind
    Erase m_sortPrimaryNum
    Erase m_sortPrimaryStr
    m_canNarrowPrev = False
    m_prevGlobalLower = vbNullString
    m_prevColFilterRev = -1
    m_totalRows = 0
    m_rowCap = 0
    m_viewCount = 0
    m_cellStyleCount = 0
    m_cellStyleCap = 0
    m_hasRowStyles = False
    m_activeViewRow = -1
    m_anchorViewRow = -1
    m_hasTrackedActiveSrc = False
    m_trackedActiveSrc = -1
    ClearCellSelectionState
    m_hoverViewRow = -1
    m_hoverGutterRow = -1
    m_hoverCorner = False
    m_renderedFirstRow = -1
    m_renderedLastRow = -1
    Erase m_usedSlotStamp
    m_usedSlotStampCap = 0
    m_renderStamp = 0
    m_lastDownInGutter = False
    m_lastDownValidCell = False
    m_topViewRow = 0
    m_tier2ScrollCarry = 0!
    ClearUndoHistory
    '
    If Not KeepColumns Then
        Erase m_sortRules
        m_sortCount = 0
        m_globalFilter = vbNullString
        SyncSearchBoxText
        m_colFilterRev = m_colFilterRev + 1
        m_showSummaryRow = False
        m_frozenColumns = 0
        m_activeCol = 0
        m_anchorCol = 0
        m_focusCol = 0
        m_hoverFilterBtnCol = -1
        If m_boundColumn >= 1 Then m_boundColumn = 0
        m_textColumn = -1
        m_colCount = 1
        m_colCap = 1
        ReDim m_cols(0 To 0)
        InitDefaultColumn 0
    Else
        InvalidateAllColumnStats
    End If
    '
    If m_isInitialized And m_updateDepth = 0 Then
        m_dirtyData = False
        m_dirtyLayout = False
        m_dirtyViewport = False
        SetScrollPositions 0!, 0!
        UpdateLayout
        RefreshAll
    Else
        m_dirtyData = False
        m_dirtyLayout = True
        m_dirtyViewport = True
    End If
End Sub

'===============================================================================
' Columns, Headers, AutoFit & Freeze Panes
'===============================================================================
Public Property Get ColumnCount() As Long
    ColumnCount = m_colCount
End Property

Public Property Let ColumnCount(ByVal Value As Long)
    If Value < 1 Then Value = 1
    If Value = m_colCount Then Exit Property
    '
    Dim oldCount As Long: oldCount = m_colCount
    Dim needDataRebuild As Boolean
    '
    If Value < oldCount Then
        If m_inputState.Active And m_inputState.Col >= Value Then CancelActiveInput False
        If m_fltDropOpen And (m_fltDropMode <> dpmFilter Or m_fltDropCol >= Value) Then CloseFilterDropdown
        If m_ctxMenuOpen Then CloseContextMenu
        If m_clrPickOpen Then CloseColorPicker
        If m_hoverFilterBtnCol >= Value Then m_hoverFilterBtnCol = -1
        If m_frozenColumns >= Value Then m_frozenColumns = MaxLng(0, Value - 1)
        If m_activeCol >= Value Then m_activeCol = Value - 1
        If m_anchorCol >= Value Then m_anchorCol = Value - 1
        If m_focusCol >= Value Then m_focusCol = Value - 1
        If m_hasCellSelection Then
            m_selCol1 = MinLng(m_anchorCol, m_focusCol)
            m_selCol2 = MaxLng(m_anchorCol, m_focusCol)
        End If
        '
        ' Prune sort rules referencing removed columns
        If m_sortCount > 0 Then
            Dim sRead As Long, sWrite As Long
            For sRead = 0 To m_sortCount - 1
                If m_sortRules(sRead).Col < Value Then
                    If sWrite <> sRead Then m_sortRules(sWrite) = m_sortRules(sRead)
                    sWrite = sWrite + 1
                Else
                    needDataRebuild = True
                End If
            Next sRead
            m_sortCount = sWrite
        End If
        '
        ' Prune cell styles referencing removed columns & rebuild per-row style links
        If m_cellStyleCount > 0 Then
            Dim csRead As Long, csWrite As Long
            For csRead = 0 To m_cellStyleCount - 1
                If m_cellStyles(csRead).Col < Value Then
                    If csWrite <> csRead Then m_cellStyles(csWrite) = m_cellStyles(csRead)
                    csWrite = csWrite + 1
                End If
            Next csRead
            If csWrite <> m_cellStyleCount Then
                m_cellStyleCount = csWrite
                RebuildCellStyleRowLinks
            End If
        End If
        '
        Dim remCol As Long, remR As Long
        For remCol = Value To oldCount - 1
            If IsColumnFiltered(remCol) Then
                ResetColumnFilterSpec remCol
                needDataRebuild = True
            End If
            For remR = 0 To m_totalRows - 1
                m_data(remCol, remR) = Empty
            Next remR
        Next remCol
        If m_boundColumn >= Value Then m_boundColumn = Value - 1
        If m_textColumn >= Value Then m_textColumn = -1
        If LenB(Trim$(m_globalFilter)) > 0 Then needDataRebuild = True
        ClearUndoHistory
    End If
    '
    EnsureDataCapacity m_totalRows, Value
    If Value > m_colCap Then
        ReDim Preserve m_cols(0 To Value - 1)
        m_colCap = Value
    End If
    '
    Dim c As Long
    For c = oldCount To Value - 1
        InitDefaultColumn c
    Next c
    m_colCount = Value
    If m_activeCol >= m_colCount Then m_activeCol = m_colCount - 1
    If Value < oldCount Then
        If Not IsVisibleCol(m_activeCol) Or m_hasCellSelection Then SanitizeHiddenColumn Value
    End If
    InvalidateAllSearchCache
    '
    Dim prevViewCnt As Long: prevViewCnt = m_viewCount
    RequestRefresh DataChanged:=needDataRebuild, LayoutChanged:=True
    If needDataRebuild Then
        If m_updateDepth = 0 Then
            If m_viewCount <> prevViewCnt Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Else
            m_dirtyFilterEvent = True
        End If
    End If
End Property

Public Property Get ColumnWidths() As String
    Dim parts() As String
    ReDim parts(0 To m_colCount - 1)
    Dim c As Long, wVal As Double
    For c = 0 To m_colCount - 1
        If Not m_cols(c).Visible Then
            parts(c) = "0"
        ElseIf m_cols(c).FlexWeight > 0! Then
            If Abs(m_cols(c).FlexWeight - 1!) < 0.001! Then
                parts(c) = "*"
            Else
                wVal = Round(CDbl(m_cols(c).FlexWeight), 2)
                parts(c) = Trim$(Str$(wVal))
                If Left$(parts(c), 1) = "." Then parts(c) = "0" & parts(c)
                parts(c) = parts(c) & "*"
            End If
        Else
            wVal = Round(CDbl(m_cols(c).Width), 2)
            parts(c) = Trim$(Str$(wVal))
            If Left$(parts(c), 1) = "." Then parts(c) = "0" & parts(c)
        End If
    Next c
    ColumnWidths = Join(parts, ";")
End Property

Public Property Let ColumnWidths(ByVal Value As String)
    Dim clean As String: clean = Trim$(Replace(Value, "pt", vbNullString, , , vbTextCompare))
    If LenB(clean) = 0 Then
        AutoWidths
        Exit Property
    End If
    '
    Dim sep As String
    If InStr(1, clean, ";") > 0 Then
        sep = ";"
    ElseIf InStr(1, clean, ",") > 0 Then
        ' Treat comma as column delimiter (use ";" when passing comma-decimal values)
        sep = ","
    Else
        sep = ";"
    End If
    '
    Dim parts() As String: parts = Split(clean, sep)
    Dim ub As Long: ub = UBound(parts)
    If ub + 1 > m_colCount Then Me.ColumnCount = ub + 1
    '
    If m_inputState.Active Then CancelActiveInput True
    Dim i As Long, w As Single, flx As Single, visChanged As Boolean, wasVis As Boolean
    Dim tok As String, rawTok As String
    For i = 0 To ub
        rawTok = Trim$(parts(i))
        tok = Replace(rawTok, ",", ".")
        wasVis = m_cols(i).Visible
        If LCase$(tok) = "fill" Or tok = "*" Then
            m_cols(i).Visible = True
            m_cols(i).FlexWeight = 1!
            If m_cols(i).Width < MIN_COL_WIDTH_PT Then m_cols(i).Width = SnapX(65!)
            If m_cols(i).Visible <> wasVis Then visChanged = True
        ElseIf Right$(tok, 1) = "*" Then
            Dim wPart As String: wPart = Trim$(Left$(tok, Len(tok) - 1))
            If LenB(wPart) = 0 Then
                flx = 1!
            ElseIf IsNumeric(wPart) Then
                flx = CSng(Val(wPart))
            Else
                flx = 0!
            End If
            If flx > 0! Then
                m_cols(i).Visible = True
                m_cols(i).FlexWeight = flx
                If m_cols(i).Width < MIN_COL_WIDTH_PT Then m_cols(i).Width = SnapX(65!)
            Else
                m_cols(i).FlexWeight = 0!
            End If
            If m_cols(i).Visible <> wasVis Then visChanged = True
        ElseIf LenB(tok) > 0 And (IsNumeric(tok) Or IsNumeric(rawTok)) Then
            m_cols(i).FlexWeight = 0!
            w = CSng(Val(tok))
            If w <= 0! Then
                m_cols(i).Visible = False
                m_cols(i).Width = 0!
                SanitizeHiddenColumn i
            Else
                m_cols(i).Visible = True
                m_cols(i).Width = SnapX(w)
            End If
            If m_cols(i).Visible <> wasVis Then visChanged = True
        End If
    Next i
    Dim rebWidths As Boolean
    If visChanged Then
        m_searchCacheAllocated = False
        m_canNarrowPrev = False
        rebWidths = (LenB(Trim$(m_globalFilter)) > 0)
    End If
    Dim prevViewW As Long: prevViewW = m_viewCount
    RequestRefresh DataChanged:=rebWidths, LayoutChanged:=True
    If rebWidths Then
        If m_updateDepth = 0 Then
            If m_viewCount <> prevViewW Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Else
            m_dirtyFilterEvent = True
        End If
    End If
End Property

Public Sub AutoWidths()
    If Not m_isInitialized Or m_colCount <= 0 Then Exit Sub
    Dim visCols As Long, c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible Then visCols = visCols + 1
    Next c
    If visCols = 0 Then Exit Sub
    '
    Dim availW As Single: availW = m_hostFrame.InsideWidth - GutterWidthPt() - SnapX(14!)
    If availW < visCols * MIN_COL_WIDTH_PT Then availW = visCols * MIN_COL_WIDTH_PT
    Dim eachW As Single: eachW = SnapX(availW / visCols)
    If eachW < MIN_COL_WIDTH_PT Then eachW = MIN_COL_WIDTH_PT
    '
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible Then
            m_cols(c).FlexWeight = 0!
            m_cols(c).Width = eachW
        End If
    Next c
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Sub

Public Sub AutoFitColumns(Optional ByVal Col As Long = -1 _
                        , Optional ByVal IncludeHeader As Boolean = True _
                        , Optional ByVal MaxWidth As Single = 420!)
    If Col <> -1 Then CheckColBounds Col, "AutoFitColumns"
    If Not m_isInitialized Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    EnsureProjectionCurrent
    EnsureMeasureLabel
    '
    Dim cStart As Long, cEnd As Long
    If Col >= 0 Then
        cStart = Col: cEnd = Col
    Else
        cStart = 0: cEnd = m_colCount - 1
    End If
    '
    Dim c As Long
    For c = cStart To cEnd
        If m_cols(c).Visible Then
            m_cols(c).FlexWeight = 0!
            m_cols(c).Width = MeasureBestColumnWidth(c, IncludeHeader, MaxWidth)
        End If
    Next c
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Sub

Public Property Get FrozenColumns() As Long
    FrozenColumns = m_frozenColumns
End Property

Public Property Let FrozenColumns(ByVal Value As Long)
    If Value < 0 Then Value = 0
    If Value >= m_colCount Then Value = m_colCount - 1
    If Value < 0 Then Value = 0
    If m_frozenColumns = Value Then Exit Property
    CancelActiveInput False
    CloseAllPopups
    m_frozenColumns = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get FreezeLineColor() As Long
    FreezeLineColor = m_freezeLineColor
End Property

Public Property Let FreezeLineColor(ByVal Value As Long)
    m_freezeLineColor = Value
    If m_isInitialized Then
        m_freezeLine.BackColor = Value
    End If
End Property

Public Sub ConfigureColumn(ByVal Col As Long _
                         , Optional ByVal Header As Variant _
                         , Optional ByVal Width As Single = -1! _
                         , Optional ByVal Align As MSForms.fmTextAlign = fmTextAlignLeft _
                         , Optional ByVal NumberFormat As String = vbNullString _
                         , Optional ByVal ColType As lbColumnType = lbColText _
                         , Optional ByVal Editable As Boolean = False _
                         , Optional ByVal Sortable As Boolean = True _
                         , Optional ByVal DataBarColor As Long = -1 _
                         , Optional ByVal FlexWeight As Single = -1!)
    If Col < 0 Then Err.Raise 381, TypeName(Me) & ".ConfigureColumn", "Invalid column index."
    If Col >= m_colCount Then Me.ColumnCount = Col + 1
    '
    With m_cols(Col)
        If Not IsMissing(Header) Then .Header = VariantToHeaderString(Header)
        If Width > 0! Then
            .Width = SnapX(Width)
            .FlexWeight = 0!
            .Visible = True
        ElseIf Width = 0! Then
            .Width = 0!
            .FlexWeight = 0!
            .Visible = False
            SanitizeHiddenColumn Col
        End If
        If FlexWeight >= 0! Then
            .FlexWeight = FlexWeight
            If FlexWeight > 0! Then
                .Visible = True
                If .Width < MIN_COL_WIDTH_PT Then .Width = SnapX(65!)
            End If
        End If
        .Align = Align
        .NumberFormat = NumberFormat
        .ColType = ColType
        .Editable = Editable
        .Sortable = Sortable
        If DataBarColor <> -1 Then .DataBarColor = DataBarColor
        .StatsValid = False
    End With
    InvalidateAllSearchCache
    Dim rebCfg As Boolean: rebCfg = NeedsProjectionRebuildForCol(Col)
    RequestRefresh DataChanged:=rebCfg, LayoutChanged:=True
End Sub

Public Sub SetHeaders(ParamArray Headers() As Variant)
    If UBound(Headers) < LBound(Headers) Then Exit Sub
    Dim c As Long
    If UBound(Headers) = LBound(Headers) And IsArray(Headers(LBound(Headers))) Then
        Dim arr As Variant: arr = Headers(LBound(Headers))
        Dim dims As Long: dims = ArrayDimensions(arr)
        If dims = 1 Then
            Dim lb As Long: lb = LBound(arr, 1)
            Dim ub As Long: ub = UBound(arr, 1)
            If ub < lb Then Exit Sub
            If ub - lb + 1 > m_colCount Then Me.ColumnCount = ub - lb + 1
            For c = 0 To ub - lb
                m_cols(c).Header = VariantToHeaderString(arr(lb + c))
            Next c
        ElseIf dims = 2 Then
            Dim r1 As Long: r1 = LBound(arr, 1)
            Dim c1 As Long: c1 = LBound(arr, 2)
            Dim c2 As Long: c2 = UBound(arr, 2)
            If UBound(arr, 1) < r1 Or c2 < c1 Then Exit Sub
            If c2 - c1 + 1 > m_colCount Then Me.ColumnCount = c2 - c1 + 1
            For c = 0 To c2 - c1
                m_cols(c).Header = VariantToHeaderString(arr(r1, c1 + c))
            Next c
        Else
            Exit Sub
        End If
    Else
        Dim cnt As Long: cnt = UBound(Headers) - LBound(Headers) + 1
        If cnt > m_colCount Then Me.ColumnCount = cnt
        For c = 0 To cnt - 1
            m_cols(c).Header = VariantToHeaderString(Headers(LBound(Headers) + c))
        Next c
    End If
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Sub

Public Property Get ColumnHeader(ByVal Col As Long) As String
    CheckColBounds Col, "ColumnHeader"
    ColumnHeader = m_cols(Col).Header
End Property

Public Property Let ColumnHeader(ByVal Col As Long, ByVal Value As String)
    CheckColBounds Col, "ColumnHeader"
    If m_cols(Col).Header = Value Then Exit Property
    m_cols(Col).Header = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get ColumnWidth(ByVal Col As Long) As Single
    CheckColBounds Col, "ColumnWidth"
    ColumnWidth = m_cols(Col).Width
End Property

Public Property Let ColumnWidth(ByVal Col As Long, ByVal Value As Single)
    CheckColBounds Col, "ColumnWidth"
    If m_inputState.Active And m_inputState.Col <> Col Then CancelActiveInput True
    Dim wasVis As Boolean: wasVis = m_cols(Col).Visible
    If Value <= 0! Then
        m_cols(Col).Width = 0!
        m_cols(Col).FlexWeight = 0!
        m_cols(Col).Visible = False
        SanitizeHiddenColumn Col
    Else
        m_cols(Col).Width = SnapX(Value)
        m_cols(Col).FlexWeight = 0!
        m_cols(Col).Visible = True
    End If
    Dim rebW As Boolean
    If m_cols(Col).Visible <> wasVis Then
        m_searchCacheAllocated = False
        m_canNarrowPrev = False
        rebW = (LenB(Trim$(m_globalFilter)) > 0)
    End If
    Dim prevViewCW As Long: prevViewCW = m_viewCount
    RequestRefresh DataChanged:=rebW, LayoutChanged:=True
    If rebW Then
        If m_updateDepth = 0 Then
            If m_viewCount <> prevViewCW Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Else
            m_dirtyFilterEvent = True
        End If
    End If
End Property

Public Property Get ColumnFlexWeight(ByVal Col As Long) As Single
    CheckColBounds Col, "ColumnFlexWeight"
    ColumnFlexWeight = m_cols(Col).FlexWeight
End Property

Public Property Let ColumnFlexWeight(ByVal Col As Long, ByVal Value As Single)
    CheckColBounds Col, "ColumnFlexWeight"
    If Value < 0! Then Value = 0!
    If Abs(m_cols(Col).FlexWeight - Value) < 0.0001! Then Exit Property
    m_cols(Col).FlexWeight = Value
    Dim wasVis As Boolean: wasVis = m_cols(Col).Visible
    If Value > 0! Then
        m_cols(Col).Visible = True
        If m_cols(Col).Width < MIN_COL_WIDTH_PT Then m_cols(Col).Width = SnapX(65!)
    End If
    Dim rebFlx As Boolean
    If m_cols(Col).Visible <> wasVis Then
        m_searchCacheAllocated = False
        m_canNarrowPrev = False
        rebFlx = (LenB(Trim$(m_globalFilter)) > 0)
    End If
    Dim prevViewFlx As Long: prevViewFlx = m_viewCount
    RequestRefresh DataChanged:=rebFlx, LayoutChanged:=True
    If rebFlx Then
        If m_updateDepth = 0 Then
            If m_viewCount <> prevViewFlx Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Else
            m_dirtyFilterEvent = True
        End If
    End If
End Property

Public Property Get ColumnAlign(ByVal Col As Long) As MSForms.fmTextAlign
    CheckColBounds Col, "ColumnAlign"
    ColumnAlign = m_cols(Col).Align
End Property

Public Property Let ColumnAlign(ByVal Col As Long, ByVal Value As MSForms.fmTextAlign)
    CheckColBounds Col, "ColumnAlign"
    If m_cols(Col).Align = Value Then Exit Property
    m_cols(Col).Align = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get ColumnFormat(ByVal Col As Long) As String
    CheckColBounds Col, "ColumnFormat"
    ColumnFormat = m_cols(Col).NumberFormat
End Property

Public Property Let ColumnFormat(ByVal Col As Long, ByVal Value As String)
    CheckColBounds Col, "ColumnFormat"
    If m_cols(Col).NumberFormat = Value Then Exit Property
    m_cols(Col).NumberFormat = Value
    InvalidateAllSearchCache
    Dim rebFmt As Boolean: rebFmt = NeedsProjectionRebuildForCol(Col)
    RequestRefresh DataChanged:=rebFmt, LayoutChanged:=rebFmt
End Property

Public Property Get ColumnType(ByVal Col As Long) As lbColumnType
    CheckColBounds Col, "ColumnType"
    ColumnType = m_cols(Col).ColType
End Property

Public Property Let ColumnType(ByVal Col As Long, ByVal Value As lbColumnType)
    CheckColBounds Col, "ColumnType"
    If m_cols(Col).ColType = Value Then Exit Property
    m_cols(Col).ColType = Value
    m_cols(Col).StatsValid = False
    InvalidateAllSearchCache
    Dim rebTyp As Boolean: rebTyp = NeedsProjectionRebuildForCol(Col)
    RequestRefresh DataChanged:=rebTyp, LayoutChanged:=True
End Property

Public Property Get ColumnVisible(ByVal Col As Long) As Boolean
    CheckColBounds Col, "ColumnVisible"
    ColumnVisible = m_cols(Col).Visible
End Property

Public Property Let ColumnVisible(ByVal Col As Long, ByVal Value As Boolean)
    CheckColBounds Col, "ColumnVisible"
    If m_cols(Col).Visible = Value And (Not Value Or m_cols(Col).Width > 0!) Then Exit Property
    m_cols(Col).Visible = Value
    If Value Then
        If m_cols(Col).Width < MIN_COL_WIDTH_PT Then m_cols(Col).Width = SnapX(65!)
    Else
        SanitizeHiddenColumn Col
    End If
    InvalidateAllSearchCache
    Dim rebVis As Boolean: rebVis = (LenB(Trim$(m_globalFilter)) > 0)
    Dim prevViewVis As Long: prevViewVis = m_viewCount
    RequestRefresh DataChanged:=rebVis, LayoutChanged:=True
    If rebVis Then
        If m_updateDepth = 0 Then
            If m_viewCount <> prevViewVis Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Else
            m_dirtyFilterEvent = True
        End If
    End If
End Property

Public Property Get ColumnEditable(ByVal Col As Long) As Boolean
    CheckColBounds Col, "ColumnEditable"
    ColumnEditable = m_cols(Col).Editable
End Property

Public Property Let ColumnEditable(ByVal Col As Long, ByVal Value As Boolean)
    CheckColBounds Col, "ColumnEditable"
    m_cols(Col).Editable = Value
End Property

Public Sub SetColumnPickList(ByVal Col As Long _
                           , ByVal Items As Variant _
                           , Optional ByVal StrictMatch As Boolean = False)
    If Col < 0 Then Err.Raise 381, TypeName(Me) & ".SetColumnPickList", "Invalid column index."
    If Col >= m_colCount Then Me.ColumnCount = Col + 1
    '
    Dim parsed() As String
    Dim cnt As Long: cnt = ParsePickListVariant(Items, parsed)
    With m_cols(Col)
        If cnt <= 0 Then
            .HasPickList = False
            .PickListStrict = False
            .PickListCount = 0
            Erase .PickListItems
        Else
            .HasPickList = True
            .PickListStrict = StrictMatch
            .PickListCount = cnt
            .PickListItems = parsed
            .Editable = True
        End If
    End With
End Sub

Public Sub ClearColumnPickList(ByVal Col As Long)
    CheckColBounds Col, "ClearColumnPickList"
    If m_fltDropOpen And m_fltDropMode = dpmPickList And m_inputState.Active And m_inputState.Col = Col Then
        CloseFilterDropdown
    End If
    With m_cols(Col)
        .HasPickList = False
        .PickListStrict = False
        .PickListCount = 0
        Erase .PickListItems
    End With
End Sub

Public Function HasColumnPickList(ByVal Col As Long) As Boolean
    CheckColBounds Col, "HasColumnPickList"
    HasColumnPickList = m_cols(Col).HasPickList
End Function

Public Sub OpenColumnChooser()
    If Not m_isInitialized Or Not m_enabled Or m_colCount <= 0 Then Exit Sub
    OpenColumnChooserAt -1!
End Sub

Public Property Get ColumnSortable(ByVal Col As Long) As Boolean
    CheckColBounds Col, "ColumnSortable"
    ColumnSortable = m_cols(Col).Sortable
End Property

Public Property Let ColumnSortable(ByVal Col As Long, ByVal Value As Boolean)
    CheckColBounds Col, "ColumnSortable"
    If m_cols(Col).Sortable = Value Then Exit Property
    m_cols(Col).Sortable = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get ShowHeaders() As Boolean
    ShowHeaders = m_showHeaders
End Property

Public Property Let ShowHeaders(ByVal Value As Boolean)
    If m_showHeaders = Value Then Exit Property
    If Not Value Then CloseAllPopups
    m_hoverFilterBtnCol = -1
    m_showHeaders = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get AllowColumnResize() As Boolean
    AllowColumnResize = m_allowColResize
End Property

Public Property Let AllowColumnResize(ByVal Value As Boolean)
    m_allowColResize = Value
End Property

'===============================================================================
' Sorting & Filtering (Projection over m_viewMap - preserves SourceRow data)
'===============================================================================
Public Sub SortBy(ByVal Col As Long _
                , Optional ByVal Direction As lbSortDirection = lbSortAscending _
                , Optional ByVal AppendMultiSort As Boolean = False)
    CheckColBounds Col, "SortBy"
    CancelActiveInput True
    CloseAllPopups
    '
    CaptureTrackedActiveSrc
    Dim existingIdx As Long: existingIdx = -1
    Dim i As Long
    '
    If AppendMultiSort And m_sortCount > 0 Then
        For i = 0 To m_sortCount - 1
            If m_sortRules(i).Col = Col Then
                existingIdx = i
                Exit For
            End If
        Next i
        If Direction = lbSortNone Then
            If existingIdx >= 0 Then
                For i = existingIdx To m_sortCount - 2
                    m_sortRules(i) = m_sortRules(i + 1)
                Next i
                m_sortCount = m_sortCount - 1
            End If
        ElseIf existingIdx >= 0 Then
            m_sortRules(existingIdx).Direction = Direction
        Else
            ReDim Preserve m_sortRules(0 To m_sortCount)
            m_sortRules(m_sortCount).Col = Col
            m_sortRules(m_sortCount).Direction = Direction
            m_sortCount = m_sortCount + 1
        End If
    Else
        If Direction = lbSortNone Then
            m_sortCount = 0
            Erase m_sortRules
        Else
            ReDim m_sortRules(0 To 0)
            m_sortRules(0).Col = Col
            m_sortRules(0).Direction = Direction
            m_sortCount = 1
        End If
    End If
    '
    m_canNarrowPrev = False
    RequestRefresh DataChanged:=True, LayoutChanged:=False
End Sub

Public Sub ClearSort()
    If m_sortCount = 0 Then Exit Sub
    CancelActiveInput True
    CloseAllPopups
    CaptureTrackedActiveSrc
    m_sortCount = 0
    Erase m_sortRules
    m_canNarrowPrev = False
    RequestRefresh DataChanged:=True, LayoutChanged:=False
End Sub

Public Function GetColumnSortDirection(ByVal Col As Long) As lbSortDirection
    Dim i As Long
    For i = 0 To m_sortCount - 1
        If m_sortRules(i).Col = Col Then
            GetColumnSortDirection = m_sortRules(i).Direction
            Exit Function
        End If
    Next i
    GetColumnSortDirection = lbSortNone
End Function

Public Property Get ShowRowSelector() As Boolean
    ShowRowSelector = m_showRowSelector
End Property

Public Property Let ShowRowSelector(ByVal Value As Boolean)
    If m_showRowSelector = Value Then Exit Property
    m_showRowSelector = Value
    m_hoverGutterRow = -1
    m_hoverCorner = False
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get ShowFilters() As Boolean
    ShowFilters = m_showFilters
End Property

Public Property Let ShowFilters(ByVal Value As Boolean)
    If m_showFilters = Value Then Exit Property
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    m_hoverFilterBtnCol = -1
    m_showFilters = Value
    '
    ' Excel AutoFilter behavior: turning Filter off clears active column filters so rows are not left hidden
    If Not Value And HasColumnFilters() Then
        CaptureTrackedActiveSrc
        Dim c As Long
        For c = 0 To m_colCount - 1
            If IsColumnFiltered(c) Then ResetColumnFilterSpec c
        Next c
        m_topViewRow = 0
        If m_isInitialized And m_updateDepth = 0 Then SetScrollVertical 0!
        RequestRefresh DataChanged:=True, LayoutChanged:=True
        If m_updateDepth = 0 Then
            RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Else
            m_dirtyFilterEvent = True
        End If
    Else
        RequestRefresh DataChanged:=False, LayoutChanged:=True
    End If
End Property

' Backward-compatible alias for ShowFilters
Public Property Get ShowFilterRow() As Boolean
    ShowFilterRow = m_showFilters
End Property

Public Property Let ShowFilterRow(ByVal Value As Boolean)
    Me.ShowFilters = Value
End Property

Public Property Get ColumnFilter(ByVal Col As Long) As String
    CheckColBounds Col, "ColumnFilter"
    If LenB(m_cols(Col).FilterText) > 0 Then
        ColumnFilter = m_cols(Col).FilterText
    ElseIf m_cols(Col).HasCondFilter Then
        ColumnFilter = m_cols(Col).CondSummary
    ElseIf m_cols(Col).HasValueSet Then
        ColumnFilter = m_cols(Col).ValueSetSummary
    Else
        ColumnFilter = vbNullString
    End If
End Property

Public Property Let ColumnFilter(ByVal Col As Long, ByVal Value As String)
    CheckColBounds Col, "ColumnFilter"
    If m_cols(Col).FilterText = Value And Not m_cols(Col).HasValueSet Then
        If Not m_cols(Col).HasCondFilter Or LenB(Value) > 0 Then Exit Property
    End If
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    CaptureTrackedActiveSrc
    ResetColumnFilterSpec Col
    Dim trimmed As String: trimmed = Trim$(Value)
    If LenB(trimmed) > 0 Then
        m_cols(Col).FilterText = Value
        TryHydrateCondFromExpr Col, trimmed
    End If
    m_topViewRow = 0
    If m_isInitialized And m_updateDepth = 0 Then SetScrollVertical 0!
    RequestRefresh DataChanged:=True, LayoutChanged:=True
    If m_updateDepth = 0 Then
        RaiseEvent FilterChanged(m_viewCount, m_totalRows)
    Else
        m_dirtyFilterEvent = True
    End If
End Property

Private Function TryHydrateCondFromExpr(ByVal Col As Long, ByRef expr As String) As Boolean
    Dim dKind As ColFilterDataKind: dKind = DetectColumnFilterKind(Col)
    If dKind = cfkBoolean Then Exit Function
    '
    Dim op As CondOpCode, rhs As String, isRelOp As Boolean
    If Left$(expr, 2) = ">=" Then
        op = copGreaterEq: rhs = Trim$(Mid$(expr, 3)): isRelOp = True
    ElseIf Left$(expr, 2) = "<=" Then
        op = copLessEq: rhs = Trim$(Mid$(expr, 3)): isRelOp = True
    ElseIf Left$(expr, 2) = "<>" Then
        op = copNotEquals: rhs = Trim$(Mid$(expr, 3))
    ElseIf Left$(expr, 1) = ">" Then
        op = copGreater: rhs = Trim$(Mid$(expr, 2)): isRelOp = True
    ElseIf Left$(expr, 1) = "<" Then
        op = copLess: rhs = Trim$(Mid$(expr, 2)): isRelOp = True
    ElseIf Left$(expr, 1) = "=" Then
        op = copEquals: rhs = Trim$(Mid$(expr, 2))
    ElseIf InStr(1, expr, "?") = 0 And InStr(1, expr, "#") = 0 And InStr(1, expr, "[") = 0 Then
        If Left$(expr, 1) = "*" And Right$(expr, 1) = "*" And Len(expr) >= 3 Then
            Dim midPart As String: midPart = Mid$(expr, 2, Len(expr) - 2)
            If InStr(1, midPart, "*") = 0 And dKind = cfkText Then
                op = copContains: rhs = midPart
            End If
        ElseIf Right$(expr, 1) = "*" And InStr(1, Left$(expr, Len(expr) - 1), "*") = 0 And dKind = cfkText Then
            op = copBeginsWith: rhs = Left$(expr, Len(expr) - 1)
        ElseIf Left$(expr, 1) = "*" And InStr(1, Mid$(expr, 2), "*") = 0 And dKind = cfkText Then
            op = copEndsWith: rhs = Mid$(expr, 2)
        ElseIf InStr(1, expr, "*") = 0 And dKind = cfkText Then
            op = copContains: rhs = expr
        End If
    End If
    '
    If op = copNone Or LenB(rhs) = 0 Then Exit Function
    ' For >, >=, <, <= on empty/mixed text columns where rhs is numeric/date, let FilterText handle numeric/date comparison!
    If isRelOp And dKind = cfkText Then
        If IsNumeric(rhs) Or IsDate(rhs) Then Exit Function
    End If
    Dim testCl As CompiledClause
    If Not CompileSingleClause(Col, dKind, op, rhs, testCl) Then Exit Function
    '
    With m_cols(Col)
        .HasCondFilter = True
        .CondDataKind = dKind
        .CondOp1 = op
        .CondVal1 = rhs
        .CondJoinOr = False
        .CondOp2 = copNone
        .CondVal2 = vbNullString
        .CondSummary = FormatSingleClauseSummary(dKind, op, rhs)
    End With
    m_colFilterRev = m_colFilterRev + 1
    TryHydrateCondFromExpr = True
End Function

Public Property Get GlobalFilter() As String
    GlobalFilter = m_globalFilter
End Property

Public Property Let GlobalFilter(ByVal Value As String)
    If m_globalFilter = Value Then Exit Property
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    CaptureTrackedActiveSrc
    m_globalFilter = Value
    SyncSearchBoxText
    m_topViewRow = 0
    If m_isInitialized And m_updateDepth = 0 Then SetScrollVertical 0!
    RequestRefresh DataChanged:=True, LayoutChanged:=True
    If m_updateDepth = 0 Then
        RaiseEvent FilterChanged(m_viewCount, m_totalRows)
    Else
        m_dirtyFilterEvent = True
    End If
End Property

Public Sub ClearFilters()
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    CaptureTrackedActiveSrc
    Dim changed As Boolean
    If LenB(m_globalFilter) > 0 Then
        m_globalFilter = vbNullString
        SyncSearchBoxText
        changed = True
    End If
    Dim c As Long
    For c = 0 To m_colCount - 1
        If LenB(m_cols(c).FilterText) > 0 Or m_cols(c).HasValueSet Or m_cols(c).HasCondFilter Then
            ResetColumnFilterSpec c
            changed = True
        End If
    Next c
    If Not changed Then Exit Sub
    '
    RequestRefresh DataChanged:=True, LayoutChanged:=True
    If m_activeViewRow >= 0 And m_updateDepth = 0 Then EnsureVisibleInternal m_activeViewRow, -1, True
    If m_updateDepth = 0 Then
        RaiseEvent FilterChanged(m_viewCount, m_totalRows)
    Else
        m_dirtyFilterEvent = True
    End If
End Sub

Public Sub FilterByValue(ByVal Col As Long _
                       , ByVal Value As Variant _
                       , Optional ByVal Exclude As Boolean = False)
    CheckColBounds Col, "FilterByValue"
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    Dim dispVal As String
    If m_cols(Col).ColType = lbColColorBadge And VarType(Value) = vbString Then
        Dim dummyC As Long, dummyH As Boolean
        ParseBadgeValue Value, False, 0, dummyC, dispVal, dummyH
    Else
        dispVal = GetCellFilterDisplay(Value, Col)
    End If
    ApplyQuickCellValueFilter Col, dispVal, Exclude
End Sub

Public Function ViewToSourceRow(ByVal ViewRow As Long) As Long
    EnsureProjectionCurrent
    If ViewRow < 0 Or ViewRow >= m_viewCount Then
        ViewToSourceRow = -1
    Else
        ViewToSourceRow = m_viewMap(ViewRow)
    End If
End Function

Public Function SourceToViewRow(ByVal SourceRow As Long) As Long
    EnsureProjectionCurrent
    If SourceRow < 0 Or SourceRow >= m_totalRows Then
        SourceToViewRow = -1
        Exit Function
    End If
    If m_viewCount = m_totalRows And m_sortCount = 0 Then
        SourceToViewRow = SourceRow
        Exit Function
    End If
    Dim v As Long
    For v = 0 To m_viewCount - 1
        If m_viewMap(v) = SourceRow Then
            SourceToViewRow = v
            Exit Function
        End If
    Next v
    SourceToViewRow = -1
End Function

'===============================================================================
' Selection, Navigation & 0-based BoundColumn / TextColumn
'===============================================================================
Public Property Get MultiSelect() As MSForms.fmMultiSelect
    MultiSelect = m_multiSelect
End Property

Public Property Let MultiSelect(ByVal Value As MSForms.fmMultiSelect)
    If m_multiSelect = Value Then Exit Property
    EnsureProjectionCurrent
    m_multiSelect = Value
    Dim needsRepaint As Boolean
    If m_multiSelect = fmMultiSelectSingle Then
        If m_selectedSourceCount > 0 Then
            Dim keepSrc As Long: keepSrc = -1
            If m_activeViewRow >= 0 And m_activeViewRow < m_viewCount Then
                If m_selected(m_viewMap(m_activeViewRow)) Then keepSrc = m_viewMap(m_activeViewRow)
            End If
            If keepSrc < 0 Then
                Dim vScan As Long
                For vScan = 0 To m_viewCount - 1
                    If m_selected(m_viewMap(vScan)) Then
                        keepSrc = m_viewMap(vScan)
                        m_activeViewRow = vScan
                        m_anchorViewRow = vScan
                        Exit For
                    End If
                Next vScan
            End If
            If m_selectedSourceCount > IIf(keepSrc >= 0, 1, 0) Then
                ClearAllSelectedFlags
                If keepSrc >= 0 Then SetSourceRowSelected keepSrc, True
                needsRepaint = True
            End If
        End If
        If m_hasCellSelection And (m_selRow1 < m_selRow2 Or m_selCol1 < m_selCol2) Then
            If m_activeViewRow >= 0 Then
                SetSingleCellRect m_activeViewRow, ClampLng(m_activeCol, 0, m_colCount - 1)
            Else
                ClearCellSelectionState
            End If
            needsRepaint = True
        End If
    End If
    If needsRepaint Then RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get HasCellSelection() As Boolean
    EnsureProjectionCurrent
    HasCellSelection = (m_hasCellSelection And m_selRow1 >= 0 And m_selRow2 >= m_selRow1 And m_selRow2 < m_viewCount _
        And m_selCol1 >= 0 And m_selCol2 >= m_selCol1 And m_selCol2 < m_colCount)
End Property

Public Property Get SelStartRow() As Long
    SelStartRow = IIf(Me.HasCellSelection, m_selRow1, -1)
End Property

Public Property Get SelEndRow() As Long
    SelEndRow = IIf(Me.HasCellSelection, m_selRow2, -1)
End Property

Public Property Get SelStartCol() As Long
    SelStartCol = IIf(Me.HasCellSelection, m_selCol1, -1)
End Property

Public Property Get SelEndCol() As Long
    SelEndCol = IIf(Me.HasCellSelection, m_selCol2, -1)
End Property

Public Sub SelectRange(ByVal StartViewRow As Long _
                     , ByVal StartCol As Long _
                     , Optional ByVal EndViewRow As Long = -1 _
                     , Optional ByVal EndCol As Long = -1)
    If m_locked Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    EnsureProjectionCurrent
    If StartViewRow < 0 Or StartViewRow >= m_viewCount Then
        Err.Raise 381, TypeName(Me) & ".SelectRange", "Invalid StartViewRow index."
    End If
    CheckColBounds StartCol, "SelectRange"
    '
    Dim r2 As Long: r2 = IIf(EndViewRow < 0, StartViewRow, EndViewRow)
    Dim c2 As Long: c2 = IIf(EndCol < 0, StartCol, EndCol)
    If r2 < 0 Or r2 >= m_viewCount Then
        Err.Raise 381, TypeName(Me) & ".SelectRange", "Invalid EndViewRow index."
    End If
    CheckColBounds c2, "SelectRange"
    '
    If m_multiSelect = fmMultiSelectSingle Then
        r2 = StartViewRow
        c2 = StartCol
    End If
    '
    ClearAllSelectedFlags
    m_activeViewRow = StartViewRow
    m_activeCol = StartCol
    m_anchorViewRow = StartViewRow
    m_anchorCol = StartCol
    m_focusViewRow = r2
    m_focusCol = c2
    m_hasCellSelection = True
    m_selRow1 = MinLng(StartViewRow, r2)
    m_selRow2 = MaxLng(StartViewRow, r2)
    m_selCol1 = MinLng(StartCol, c2)
    m_selCol2 = MaxLng(StartCol, c2)
    '
    If m_updateDepth = 0 Then EnsureVisible StartViewRow, StartCol
    RequestRefresh DataChanged:=False, LayoutChanged:=False
    RaiseEvent Change
End Sub

Public Property Get ListIndex() As Long
    EnsureProjectionCurrent
    ListIndex = m_activeViewRow
End Property

Public Property Let ListIndex(ByVal ViewRow As Long)
    If m_inputState.Active Then CancelActiveInput True
    EnsureProjectionCurrent
    If ViewRow < -1 Or ViewRow >= m_viewCount Then
        Err.Raise 380, TypeName(Me) & ".ListIndex", "Invalid property value."
    End If
    If m_activeViewRow = ViewRow And Not m_hasCellSelection Then
        If ViewRow >= 0 Then
            If m_selected(m_viewMap(ViewRow)) And m_selectedSourceCount = 1 Then Exit Property
        ElseIf m_selectedSourceCount = 0 Then
            Exit Property
        End If
    End If
    '
    ClearCellSelectionState
    ClearAllSelectedFlags
    m_activeViewRow = ViewRow
    m_anchorViewRow = ViewRow
    If ViewRow >= 0 Then
        SetSourceRowSelected m_viewMap(ViewRow), True
        If m_updateDepth = 0 Then EnsureVisible ViewRow
    End If
    RequestRefresh DataChanged:=False, LayoutChanged:=False
    RaiseEvent Change
End Property

Public Property Get ActiveColumn() As Long
    ActiveColumn = m_activeCol
End Property

Public Property Let ActiveColumn(ByVal Col As Long)
    CheckColBounds Col, "ActiveColumn"
    If m_activeCol = Col And Not m_inputState.Active Then Exit Property
    If m_inputState.Active Then CancelActiveInput True
    EnsureProjectionCurrent
    m_activeCol = Col
    If m_hasCellSelection And m_activeViewRow >= 0 Then
        SetSingleCellRect m_activeViewRow, Col
    End If
    If m_activeViewRow >= 0 And m_updateDepth = 0 Then EnsureVisible m_activeViewRow, Col
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get Selected(ByVal ViewRow As Long) As Boolean
    EnsureProjectionCurrent
    If ViewRow < 0 Or ViewRow >= m_viewCount Then
        Err.Raise 381, TypeName(Me) & ".Selected", "Invalid row index."
    End If
    Selected = m_selected(m_viewMap(ViewRow))
End Property

Public Property Let Selected(ByVal ViewRow As Long, ByVal Value As Boolean)
    If m_locked Then Exit Property
    If m_inputState.Active Then CancelActiveInput True
    EnsureProjectionCurrent
    If ViewRow < 0 Or ViewRow >= m_viewCount Then
        Err.Raise 381, TypeName(Me) & ".Selected", "Invalid row index."
    End If
    '
    Dim srcRow As Long: srcRow = m_viewMap(ViewRow)
    If m_selected(srcRow) = Value And Not (Value And m_hasCellSelection) Then Exit Property
    '
    If Value Then
        ClearCellSelectionState
        If m_multiSelect = fmMultiSelectSingle Then ClearAllSelectedFlags
        m_activeViewRow = ViewRow
        m_anchorViewRow = ViewRow
    End If
    SetSourceRowSelected srcRow, Value
    '
    RequestRefresh DataChanged:=False, LayoutChanged:=False
    RaiseEvent Change
End Property

Public Property Get SelectionCount() As Long
    EnsureProjectionCurrent
    If m_selectedSourceCount = 0 Or m_viewCount = 0 Then Exit Property
    If m_viewCount = m_totalRows Then
        SelectionCount = m_selectedSourceCount
        Exit Property
    End If
    Dim cnt As Long, v As Long
    For v = 0 To m_viewCount - 1
        If m_selected(m_viewMap(v)) Then cnt = cnt + 1
    Next v
    SelectionCount = cnt
End Property

Public Property Get HasSelections() As Boolean
    EnsureProjectionCurrent
    If m_selectedSourceCount = 0 Or m_viewCount = 0 Then Exit Property
    If m_viewCount = m_totalRows Then
        HasSelections = True
        Exit Property
    End If
    Dim v As Long
    For v = 0 To m_viewCount - 1
        If m_selected(m_viewMap(v)) Then
            HasSelections = True
            Exit Property
        End If
    Next v
End Property

Public Function SelectedRows() As Long()
    EnsureProjectionCurrent
    If m_selectedSourceCount = 0 Or m_viewCount = 0 Then Exit Function
    Dim maxPossible As Long: maxPossible = MinLng(m_selectedSourceCount, m_viewCount)
    Dim res() As Long: ReDim res(0 To maxPossible - 1)
    Dim v As Long, idx As Long
    For v = 0 To m_viewCount - 1
        If m_selected(m_viewMap(v)) Then
            res(idx) = v
            idx = idx + 1
            If idx = m_selectedSourceCount Then Exit For
        End If
    Next v
    If idx = 0 Then Exit Function
    If idx < maxPossible Then ReDim Preserve res(0 To idx - 1)
    SelectedRows = res
End Function

Public Function SelectedSourceRows() As Long()
    If m_selectedSourceCount = 0 Or m_totalRows = 0 Then Exit Function
    Dim res() As Long: ReDim res(0 To m_selectedSourceCount - 1)
    Dim s As Long, idx As Long
    For s = 0 To m_totalRows - 1
        If m_selected(s) Then
            res(idx) = s
            idx = idx + 1
            If idx = m_selectedSourceCount Then Exit For
        End If
    Next s
    If idx = 0 Then Exit Function
    If idx < m_selectedSourceCount Then ReDim Preserve res(0 To idx - 1)
    SelectedSourceRows = res
End Function

Public Function SelectedValues(Optional ByVal Col As Long = -2) As Variant()
    EnsureProjectionCurrent
    Dim useCol As Long
    If Col = -2 Then
        If m_boundColumn = -1 Then
            useCol = -1
        ElseIf m_boundColumn >= 0 And m_boundColumn < m_colCount Then
            useCol = m_boundColumn
        Else
            Exit Function
        End If
    ElseIf Col = -1 Then
        useCol = -1
    Else
        CheckColBounds Col, "SelectedValues"
        useCol = Col
    End If
    '
    If m_selectedSourceCount = 0 Or m_viewCount = 0 Then Exit Function
    Dim maxPossible As Long: maxPossible = MinLng(m_selectedSourceCount, m_viewCount)
    Dim res() As Variant: ReDim res(0 To maxPossible - 1)
    Dim v As Long, idx As Long
    For v = 0 To m_viewCount - 1
        If m_selected(m_viewMap(v)) Then
            If useCol = -1 Then
                res(idx) = v
            Else
                res(idx) = m_data(useCol, m_viewMap(v))
            End If
            idx = idx + 1
            If idx = m_selectedSourceCount Then Exit For
        End If
    Next v
    If idx = 0 Then Exit Function
    If idx < maxPossible Then ReDim Preserve res(0 To idx - 1)
    SelectedValues = res
End Function

Public Sub SelectAll()
    If m_locked Or m_multiSelect = fmMultiSelectSingle Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    EnsureProjectionCurrent
    If m_viewCount = 0 Then Exit Sub
    Dim hadCellSel As Boolean: hadCellSel = m_hasCellSelection
    ClearCellSelectionState
    Dim changed As Boolean, v As Long
    For v = 0 To m_viewCount - 1
        If Not m_selected(m_viewMap(v)) Then
            SetSourceRowSelected m_viewMap(v), True
            changed = True
        End If
    Next v
    If m_activeViewRow < 0 Then
        m_activeViewRow = 0
        m_anchorViewRow = 0
    End If
    If changed Or hadCellSel Then
        RequestRefresh DataChanged:=False, LayoutChanged:=False
        RaiseEvent Change
    End If
End Sub

Public Sub SelectNone()
    If m_locked Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    Dim changed As Boolean, s As Long
    If m_hasCellSelection Then
        ClearCellSelectionState
        changed = True
    End If
    If m_selectedSourceCount > 0 Then
        ClearAllSelectedFlags
        changed = True
    End If
    If m_activeViewRow <> -1 Then changed = True
    m_activeViewRow = -1
    m_anchorViewRow = -1
    If changed Then
        RequestRefresh DataChanged:=False, LayoutChanged:=False
        RaiseEvent Change
    End If
End Sub

Public Sub EnsureVisible(ByVal ViewRow As Long, Optional ByVal Col As Long = -1)
    EnsureVisibleInternal ViewRow, Col, True
End Sub

Private Sub EnsureVisibleInternal(ByVal ViewRow As Long, ByVal Col As Long, ByVal RefreshIfMoved As Boolean)
    If Not m_isInitialized Then Exit Sub
    Dim prevTop As Single: prevTop = m_bodyFrame.ScrollTop
    Dim prevTopRow As Long: prevTopRow = m_topViewRow
    '
    If ViewRow >= 0 And ViewRow < m_viewCount Then
        Dim visRows As Long: visRows = FullVisibleRows()
        If visRows < 1 Then visRows = 1
        '
        If Not m_scaledScrollMode Then
            Dim rowTop As Single: rowTop = ViewRow * m_rowHeight
            Dim rowBottom As Single: rowBottom = rowTop + m_rowHeight
            Dim curTop As Single: curTop = m_bodyFrame.ScrollTop
            Dim bodyInH As Single: bodyInH = m_bodyFrame.InsideHeight
            '
            If rowTop < curTop Then
                SetScrollVertical rowTop
            ElseIf rowBottom > curTop + bodyInH Then
                SetScrollVertical SnapY(rowBottom - bodyInH)
            End If
        Else
            If ViewRow < m_topViewRow Then
                ScrollToTopViewRow ViewRow
            ElseIf ViewRow >= m_topViewRow + visRows Then
                ScrollToTopViewRow ViewRow - visRows + 1
            End If
        End If
    End If
    '
    If Col >= 0 And Col < m_colCount Then
        If m_cols(Col).Visible And Not m_cols(Col).IsFrozen Then
            Dim cLeft As Single: cLeft = m_cols(Col).Left
            Dim cRight As Single: cRight = cLeft + m_cols(Col).Width
            Dim curLeft As Single: curLeft = m_bodyFrame.ScrollLeft
            Dim bodyInW As Single: bodyInW = m_bodyFrame.InsideWidth
            If cLeft < curLeft Or m_cols(Col).Width >= bodyInW Then
                SetScrollHorizontal cLeft
            ElseIf cRight > curLeft + bodyInW Then
                SetScrollHorizontal SnapX(cRight - bodyInW)
            End If
        End If
    End If
    '
    If RefreshIfMoved Then
        Dim movedV As Boolean
        movedV = (Abs(m_bodyFrame.ScrollTop - prevTop) > 0.05! Or m_topViewRow <> prevTopRow)
        If movedV Then RefreshViewport False
    End If
End Sub

' 0-based BoundColumn (-1 returns ListIndex)
Public Property Get BoundColumn() As Long
    BoundColumn = m_boundColumn
End Property

Public Property Let BoundColumn(ByVal Value As Long)
    If Value < -1 Then Err.Raise 380, TypeName(Me) & ".BoundColumn", "Invalid BoundColumn."
    m_boundColumn = Value
End Property

' 0-based TextColumn (-1 uses first visible column)
Public Property Get TextColumn() As Long
    TextColumn = m_textColumn
End Property

Public Property Let TextColumn(ByVal Value As Long)
    If Value < -1 Then Err.Raise 380, TypeName(Me) & ".TextColumn", "Invalid TextColumn."
    m_textColumn = Value
End Property

Public Property Get Value() As Variant
    EnsureProjectionCurrent
    If m_activeViewRow < 0 Or m_activeViewRow >= m_viewCount Then
        Value = Null
        Exit Property
    End If
    If m_boundColumn = -1 Then
        Value = m_activeViewRow
    ElseIf m_boundColumn >= 0 And m_boundColumn < m_colCount Then
        Value = m_data(m_boundColumn, m_viewMap(m_activeViewRow))
    Else
        Value = Null
    End If
End Property

Public Property Let Value(ByVal NewValue As Variant)
    If m_inputState.Active Then CancelActiveInput True
    EnsureProjectionCurrent
    If IsNull(NewValue) Then
        Me.ListIndex = -1
        Exit Property
    End If
    If m_boundColumn = -1 Then
        If IsNumeric(NewValue) Then Me.ListIndex = CLng(NewValue)
        Exit Property
    End If
    If m_boundColumn < 0 Or m_boundColumn >= m_colCount Then Exit Property
    '
    Dim v As Long
    For v = 0 To m_viewCount - 1
        If VariantsEqual(m_data(m_boundColumn, m_viewMap(v)), NewValue) Then
            Me.ListIndex = v
            Exit Property
        End If
    Next v
    Me.ListIndex = -1
End Property

Public Property Get Text() As String
    EnsureProjectionCurrent
    If m_activeViewRow < 0 Or m_activeViewRow >= m_viewCount Then
        Text = vbNullString
        Exit Property
    End If
    Dim colIdx As Long: colIdx = ResolvedTextColumn()
    If colIdx < 0 Or colIdx >= m_colCount Then Exit Property
    Text = GetCachedCellDisplay(m_viewMap(m_activeViewRow), colIdx)
End Property

Private Function EscapeTSVField(ByRef s As String) As String
    If InStr(1, s, vbTab, vbBinaryCompare) > 0 _
        Or InStr(1, s, vbCr, vbBinaryCompare) > 0 _
        Or InStr(1, s, vbLf, vbBinaryCompare) > 0 _
        Or InStr(1, s, """", vbBinaryCompare) > 0 Then
        EscapeTSVField = """" & Replace(s, """", """""") & """"
    Else
        EscapeTSVField = s
    End If
End Function

' Builds TSV string of the selected 2D cell range (or selected full rows) and copies via MSForms.DataObject
Public Function GetSelectionTSV(Optional ByVal IncludeHeaders As Boolean = True) As String
    EnsureProjectionCurrent
    Dim lines() As String
    Dim lineIdx As Long, c As Long, v As Long, p As Long
    Dim rowParts() As String
    Dim visCount As Long
    '
    If Me.HasCellSelection Then
        For c = m_selCol1 To m_selCol2
            If m_cols(c).Visible And m_cols(c).Width > 0! Then visCount = visCount + 1
        Next c
        If visCount = 0 Then Exit Function
        '
        Dim rowCnt As Long: rowCnt = m_selRow2 - m_selRow1 + 1
        ReDim lines(0 To IIf(IncludeHeaders, rowCnt, rowCnt - 1))
        If IncludeHeaders Then
            ReDim rowParts(0 To visCount - 1)
            For c = m_selCol1 To m_selCol2
                If m_cols(c).Visible And m_cols(c).Width > 0! Then
                    rowParts(p) = EscapeTSVField(m_cols(c).Header)
                    p = p + 1
                End If
            Next c
            lines(0) = Join(rowParts, vbTab)
            lineIdx = 1
        End If
        '
        For v = m_selRow1 To m_selRow2
            ReDim rowParts(0 To visCount - 1)
            p = 0
            For c = m_selCol1 To m_selCol2
                If m_cols(c).Visible And m_cols(c).Width > 0! Then
                    rowParts(p) = EscapeTSVField(GetCachedCellDisplay(m_viewMap(v), c))
                    p = p + 1
                End If
            Next c
            lines(lineIdx) = Join(rowParts, vbTab)
            lineIdx = lineIdx + 1
        Next v
        GetSelectionTSV = Join(lines, vbCrLf)
        Exit Function
    End If
    '
    If m_selectedSourceCount = 0 Or m_viewCount = 0 Then Exit Function
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then visCount = visCount + 1
    Next c
    If visCount = 0 Then Exit Function
    '
    Dim maxLines As Long: maxLines = MinLng(m_selectedSourceCount, m_viewCount)
    ReDim lines(0 To IIf(IncludeHeaders, maxLines, maxLines - 1))
    If IncludeHeaders Then
        ReDim rowParts(0 To visCount - 1)
        For c = 0 To m_colCount - 1
            If m_cols(c).Visible And m_cols(c).Width > 0! Then
                rowParts(p) = EscapeTSVField(m_cols(c).Header)
                p = p + 1
            End If
        Next c
        lines(0) = Join(rowParts, vbTab)
        lineIdx = 1
    End If
    '
    Dim selMatched As Long
    For v = 0 To m_viewCount - 1
        If m_selected(m_viewMap(v)) Then
            ReDim rowParts(0 To visCount - 1)
            p = 0
            For c = 0 To m_colCount - 1
                If m_cols(c).Visible And m_cols(c).Width > 0! Then
                    rowParts(p) = EscapeTSVField(GetCachedCellDisplay(m_viewMap(v), c))
                    p = p + 1
                End If
            Next c
            lines(lineIdx) = Join(rowParts, vbTab)
            lineIdx = lineIdx + 1
            selMatched = selMatched + 1
            If selMatched = m_selectedSourceCount Then Exit For
        End If
    Next v
    If selMatched = 0 Then Exit Function
    If lineIdx - 1 < UBound(lines) Then ReDim Preserve lines(0 To lineIdx - 1)
    GetSelectionTSV = Join(lines, vbCrLf)
End Function

Public Sub CopySelectionToClipboard(Optional ByVal IncludeHeaders As Boolean = True)
    Dim tsv As String: tsv = GetSelectionTSV(IncludeHeaders)
    If LenB(tsv) = 0 Then Exit Sub
    PutClipboardTextNative tsv
End Sub

Public Function PasteFromClipboard() As Long
    If m_locked Or Not m_enabled Then Exit Function
    EnsureProjectionCurrent
    If m_viewCount <= 0 Then Exit Function
    Dim rawClip As String: rawClip = ReadClipboardTextNative()
    If LenB(rawClip) = 0 Then Exit Function
    PasteFromClipboard = PasteTSV(rawClip)
End Function

Public Function PasteTSV(ByVal TsvText As String) As Long
    If m_locked Or Not m_enabled Or LenB(TsvText) = 0 Then Exit Function
    If m_inputState.Active Then CancelActiveInput False
    CloseAllPopups
    EnsureProjectionCurrent
    If m_viewCount <= 0 Then Exit Function
    '
    Dim rowsArr() As Variant
    Dim rowCnt As Long, maxCols As Long
    ParseTSVMatrix TsvText, rowsArr, rowCnt, maxCols
    If rowCnt <= 0 Or maxCols <= 0 Then Exit Function
    '
    ' Build ordered list of visible columns so pasted columns map across visible grid columns like Excel
    Dim visCols() As Long: ReDim visCols(0 To m_colCount - 1)
    Dim colToVisIdx() As Long: ReDim colToVisIdx(0 To m_colCount - 1)
    Dim visColCnt As Long, c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            colToVisIdx(c) = visColCnt
            visCols(visColCnt) = c
            visColCnt = visColCnt + 1
        Else
            colToVisIdx(c) = -1
        End If
    Next c
    If visColCnt <= 0 Then Exit Function
    '
    ' Single-cell clipboard fill across an active multi-cell or multi-row selection
    If rowCnt = 1 And maxCols = 1 Then
        Dim singleCellStr As String: singleCellStr = CStr(rowsArr(0)(0))
        Dim isMultiSel As Boolean
        If Me.HasCellSelection Then
            isMultiSel = (m_selRow1 < m_selRow2 Or m_selCol1 < m_selCol2)
        Else
            isMultiSel = (Me.SelectionCount > 1)
        End If
        If isMultiSel Then
            PasteTSV = ApplySinglePasteFillToSelection(singleCellStr)
            Exit Function
        End If
    End If
    '
    Dim startVRow As Long, startCol As Long
    If Me.HasCellSelection Then
        startVRow = m_selRow1
        startCol = m_selCol1
    ElseIf m_activeViewRow >= 0 And m_activeViewRow < m_viewCount Then
        startVRow = m_activeViewRow
        startCol = IIf(m_activeCol >= 0 And m_activeCol < m_colCount, m_activeCol, visCols(0))
    Else
        startVRow = 0
        startCol = visCols(0)
    End If
    Dim startVisPos As Long: startVisPos = colToVisIdx(ClampLng(startCol, 0, m_colCount - 1))
    If startVisPos < 0 Then
        startVisPos = 0
        startCol = visCols(0)
    End If
    '
    Dim prevBoundP As Variant
    If m_updateDepth = 0 Then prevBoundP = Me.Value
    Dim anchorSrc As Long: anchorSrc = m_viewMap(startVRow)
    BeginUndoBatch anchorSrc, startCol
    '
    Dim rOff As Long, cOff As Long, targetVRow As Long, targetVisPos As Long, targetCol As Long, srcR As Long
    Dim cellStr As String, rowCells As Variant
    Dim oldVal As Variant, newVal As Variant, rejected As Boolean, cancelCell As Boolean
    Dim changedCnt As Long, needsRebuild As Boolean
    Dim endVRow As Long: endVRow = startVRow
    Dim endCol As Long: endCol = startCol
    '
    For rOff = 0 To rowCnt - 1
        targetVRow = startVRow + rOff
        If targetVRow >= m_viewCount Then Exit For
        endVRow = targetVRow
        srcR = m_viewMap(targetVRow)
        rowCells = rowsArr(rOff)
        Dim rCols As Long: rCols = UBound(rowCells) + 1
        For cOff = 0 To rCols - 1
            targetVisPos = startVisPos + cOff
            If targetVisPos >= visColCnt Then Exit For
            targetCol = visCols(targetVisPos)
            If targetCol > endCol Then endCol = targetCol
            If m_cols(targetCol).Editable And m_cols(targetCol).ColType <> lbColColorSwatch Then
                cellStr = CStr(rowCells(cOff))
                oldVal = m_data(targetCol, srcR)
                rejected = False
                newVal = CoercePasteOrTypedForCell(cellStr, targetCol, oldVal, targetCol, srcR, rejected)
                If Not rejected And Not VariantsEqual(oldVal, newVal) Then
                    cancelCell = False
                    RaiseEvent CellValueChanged(srcR, targetCol, oldVal, newVal, cancelCell)
                    If Not cancelCell And Not VariantsEqual(oldVal, newVal) Then
                        RecordUndoCell srcR, targetCol, oldVal, newVal
                        m_data(targetCol, srcR) = newVal
                        m_cols(targetCol).StatsValid = False
                        InvalidateCellDisplayAndSearch srcR, targetCol
                        changedCnt = changedCnt + 1
                        If NeedsProjectionRebuildForCol(targetCol) Then needsRebuild = True
                    End If
                End If
            End If
        Next cOff
    Next rOff
    '
    CommitUndoBatch
    '
    If changedCnt > 0 Then
        Dim prevViewP As Long: prevViewP = m_viewCount
        Dim selChangedP As Boolean
        If Not needsRebuild And m_multiSelect <> fmMultiSelectSingle Then
            ClearAllSelectedFlags
            m_hasCellSelection = True
            m_activeViewRow = startVRow
            m_activeCol = startCol
            m_anchorViewRow = startVRow
            m_anchorCol = startCol
            m_focusViewRow = endVRow
            m_focusCol = endCol
            m_selRow1 = MinLng(startVRow, endVRow)
            m_selRow2 = MaxLng(startVRow, endVRow)
            m_selCol1 = MinLng(startCol, endCol)
            m_selCol2 = MaxLng(startCol, endCol)
            selChangedP = True
        End If
        InvalidatePoolBindings
        RequestRefresh DataChanged:=needsRebuild, LayoutChanged:=needsRebuild
        If needsRebuild Then
            If m_updateDepth = 0 Then
                RestoreActiveSourceRow anchorSrc
                If m_viewCount <> prevViewP Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
            Else
                m_dirtyFilterEvent = True
            End If
        End If
        If m_updateDepth = 0 Then
            If selChangedP Or Not VariantsEqual(prevBoundP, Me.Value) Then RaiseEvent Change
        End If
    End If
    PasteTSV = changedCnt
End Function

Public Property Get CanUndo() As Boolean
    CanUndo = (m_undoCount > 0 And Not m_locked And m_enabled)
End Property

Public Property Get CanRedo() As Boolean
    CanRedo = (m_redoCount > 0 And Not m_locked And m_enabled)
End Property

Public Sub ClearUndo()
    ClearUndoHistory
End Sub

Public Function Undo() As Boolean
    If Not Me.CanUndo Then Exit Function
    If m_inputState.Active Then CancelActiveInput False
    CloseAllPopups
    EnsureProjectionCurrent
    '
    Dim idx As Long: idx = (m_undoHead - 1 + MAX_UNDO_STEPS) Mod MAX_UNDO_STEPS
    Dim revBefore As Long: revBefore = m_undoRev
    Undo = ApplyUndoRedoBatch(idx, True)
    If Undo And m_undoAlloc And m_undoRev = revBefore And m_undoCount > 0 Then
        m_undoHead = idx
        m_undoCount = m_undoCount - 1
        m_redoCount = MinLng(MAX_UNDO_STEPS, m_redoCount + 1)
    End If
End Function

Public Function Redo() As Boolean
    If Not Me.CanRedo Then Exit Function
    If m_inputState.Active Then CancelActiveInput False
    CloseAllPopups
    EnsureProjectionCurrent
    '
    Dim idx As Long: idx = m_undoHead
    Dim revBefore As Long: revBefore = m_undoRev
    Redo = ApplyUndoRedoBatch(idx, False)
    If Redo And m_undoAlloc And m_undoRev = revBefore And m_redoCount > 0 Then
        m_undoHead = (m_undoHead + 1) Mod MAX_UNDO_STEPS
        m_redoCount = m_redoCount - 1
        m_undoCount = MinLng(MAX_UNDO_STEPS, m_undoCount + 1)
    End If
End Function

Public Function ToArray(Optional ByVal VisibleOnly As Boolean = True _
                      , Optional ByVal IncludeHeaders As Boolean = False _
                      , Optional ByVal VisibleColumnsOnly As Boolean = False _
                      , Optional ByVal FormattedText As Boolean = False _
                      , Optional ByVal OneBased As Boolean = False) As Variant
    If VisibleOnly Then EnsureProjectionCurrent
    '
    Dim colMap() As Long: ReDim colMap(0 To MaxLng(0, m_colCount - 1))
    Dim outCols As Long, c As Long
    For c = 0 To m_colCount - 1
        If Not VisibleColumnsOnly Or (m_cols(c).Visible And m_cols(c).Width > 0!) Then
            colMap(outCols) = c
            outCols = outCols + 1
        End If
    Next c
    '
    Dim dataRows As Long: dataRows = IIf(VisibleOnly, m_viewCount, m_totalRows)
    Dim outRows As Long: outRows = dataRows + IIf(IncludeHeaders, 1, 0)
    If outRows <= 0 Or outCols <= 0 Then
        ToArray = Empty
        Exit Function
    End If
    '
    Dim b As Long: b = IIf(OneBased, 1, 0)
    Dim arr() As Variant
    ReDim arr(b To b + outRows - 1, b To b + outCols - 1)
    '
    Dim rOut As Long: rOut = b
    Dim j As Long, srcCol As Long
    If IncludeHeaders Then
        For j = 0 To outCols - 1
            arr(rOut, b + j) = m_cols(colMap(j)).Header
        Next j
        rOut = rOut + 1
    End If
    '
    If FormattedText Then EnsureDisplayCache
    Dim r As Long, srcRow As Long
    For r = 0 To dataRows - 1
        If VisibleOnly Then srcRow = m_viewMap(r) Else srcRow = r
        For j = 0 To outCols - 1
            srcCol = colMap(j)
            If FormattedText Then
                arr(rOut, b + j) = GetCachedCellDisplay(srcRow, srcCol)
            Else
                arr(rOut, b + j) = m_data(srcCol, srcRow)
            End If
        Next j
        rOut = rOut + 1
    Next r
    ToArray = arr
End Function

Public Sub ToRange(ByVal TargetRange As Object _
                 , Optional ByVal VisibleOnly As Boolean = True _
                 , Optional ByVal IncludeHeaders As Boolean = True _
                 , Optional ByVal VisibleColumnsOnly As Boolean = True _
                 , Optional ByVal FormattedText As Boolean = False _
                 , Optional ByVal ApplyFormats As Boolean = True)
    If TargetRange Is Nothing Then
        Err.Raise 91, TypeName(Me) & ".ToRange", "TargetRange cannot be Nothing."
    End If
    If VisibleOnly Then EnsureProjectionCurrent
    '
    Dim colMap() As Long: ReDim colMap(0 To MaxLng(0, m_colCount - 1))
    Dim outCols As Long, c As Long
    For c = 0 To m_colCount - 1
        If Not VisibleColumnsOnly Or (m_cols(c).Visible And m_cols(c).Width > 0!) Then
            colMap(outCols) = c
            outCols = outCols + 1
        End If
    Next c
    '
    Dim dataRows As Long: dataRows = IIf(VisibleOnly, m_viewCount, m_totalRows)
    Dim outRows As Long: outRows = dataRows + IIf(IncludeHeaders, 1, 0)
    If outRows <= 0 Or outCols <= 0 Then Exit Sub
    '
    Dim arr() As Variant
    ReDim arr(1 To outRows, 1 To outCols)
    Dim rOut As Long: rOut = 1
    Dim j As Long, srcCol As Long, hdrStr As String
    If IncludeHeaders Then
        For j = 1 To outCols
            hdrStr = m_cols(colMap(j - 1)).Header
            If Left$(hdrStr, 1) = "=" Then hdrStr = "'" & hdrStr
            arr(1, j) = hdrStr
        Next j
        rOut = 2
    End If
    '
    If FormattedText Then EnsureDisplayCache
    Dim r As Long, srcRow As Long, dummyC As Long, dummyH As Boolean, bLbl As String, cellV As Variant
    For r = 0 To dataRows - 1
        If VisibleOnly Then srcRow = m_viewMap(r) Else srcRow = r
        For j = 1 To outCols
            srcCol = colMap(j - 1)
            If FormattedText Then
                bLbl = GetCachedCellDisplay(srcRow, srcCol)
                If Not ApplyFormats And Left$(bLbl, 1) = "=" Then bLbl = "'" & bLbl
                arr(rOut, j) = bLbl
            ElseIf m_cols(srcCol).ColType = lbColColorBadge Then
                ParseBadgeValue m_data(srcCol, srcRow), False, 0, dummyC, bLbl, dummyH
                If Left$(bLbl, 1) = "=" Then bLbl = "'" & bLbl
                arr(rOut, j) = bLbl
            Else
                cellV = m_data(srcCol, srcRow)
                If IsNull(cellV) Then
                    arr(rOut, j) = Empty
                ElseIf VarType(cellV) = vbString Then
                    If Left$(CStr(cellV), 1) = "=" Then
                        arr(rOut, j) = "'" & CStr(cellV)
                    Else
                        arr(rOut, j) = cellV
                    End If
                Else
                    arr(rOut, j) = cellV
                End If
            End If
        Next j
        rOut = rOut + 1
    Next r
    '
    Dim destRng As Object
    Set destRng = TargetRange.Cells(1, 1).Resize(outRows, outCols)
    '
    If ApplyFormats And dataRows > 0 Then
        On Error Resume Next
        Dim dataStartR As Long: dataStartR = IIf(IncludeHeaders, 2, 1)
        If FormattedText Then
            TargetRange.Cells(dataStartR, 1).Resize(dataRows, outCols).NumberFormat = "@"
        Else
            For j = 1 To outCols
                srcCol = colMap(j - 1)
                If LenB(m_cols(srcCol).NumberFormat) > 0 Then
                    TargetRange.Cells(dataStartR, j).Resize(dataRows, 1).NumberFormat = m_cols(srcCol).NumberFormat
                End If
            Next j
        End If
        On Error GoTo 0
    End If
    '
    If outRows = 1 And outCols = 1 Then
        destRng.Value = arr(1, 1)
    Else
        destRng.Value = arr
    End If
    '
    If ApplyFormats And IncludeHeaders Then
        On Error Resume Next
        destRng.Rows(1).Font.Bold = True
        On Error GoTo 0
    End If
End Sub

Public Function SaveLayout(Optional ByVal IncludeFilters As Boolean = True _
                         , Optional ByVal IncludeSort As Boolean = True) As String
    Dim secs(0 To 3) As String
    secs(0) = "CLB1"
    '
    ' Section 1: Global layout & view toggles
    Dim gParts(0 To 9) As String
    gParts(0) = "frz=" & CStr(m_frozenColumns)
    gParts(1) = "grd=" & CStr(CLng(m_gridLines))
    gParts(2) = "zeb=" & IIf(m_useAltRowColor, "1", "0")
    gParts(3) = "hdr=" & IIf(m_showHeaders, "1", "0")
    gParts(4) = "flt=" & IIf(m_showFilters, "1", "0")
    gParts(5) = "ftr=" & IIf(m_showFooter, "1", "0")
    gParts(6) = "tbr=" & IIf(m_showToolbar, "1", "0")
    gParts(7) = "gut=" & IIf(m_showRowSelector, "1", "0")
    gParts(8) = "sum=" & IIf(m_showSummaryRow, "1", "0")
    gParts(9) = "gf=" & IIf(IncludeFilters, EscapeLayoutToken(m_globalFilter), vbNullString)
    secs(1) = Join(gParts, ";")
    '
    ' Section 2: Sort rules (col:dir,...)
    If IncludeSort And m_sortCount > 0 Then
        Dim sParts() As String: ReDim sParts(0 To m_sortCount - 1)
        Dim s As Long
        For s = 0 To m_sortCount - 1
            sParts(s) = CStr(m_sortRules(s).Col) & ":" & CStr(CLng(m_sortRules(s).Direction))
        Next s
        secs(2) = Join(sParts, ",")
    End If
    '
    ' Section 3: Per-column widths, flex, visibility, summary, and filters
    If m_colCount > 0 Then
        Dim cParts() As String: ReDim cParts(0 To m_colCount - 1)
        Dim c As Long
        For c = 0 To m_colCount - 1
            With m_cols(c)
                Dim wStr As String: wStr = Trim$(Str$(Round(CDbl(.Width), 2)))
                If Left$(wStr, 1) = "." Then wStr = "0" & wStr
                Dim flxStr As String: flxStr = Trim$(Str$(Round(CDbl(.FlexWeight), 3)))
                If Left$(flxStr, 1) = "." Then flxStr = "0" & flxStr
                Dim fKind As String: fKind = "0"
                Dim fPayload As String: fPayload = vbNullString
                If IncludeFilters Then
                    If .HasCondFilter Then
                        fKind = "3"
                        fPayload = CStr(CLng(.CondDataKind)) & "~" & CStr(CLng(.CondOp1)) & "~" _
                            & EscapeLayoutToken(.CondVal1) & "~" & IIf(.CondJoinOr, "1", "0") & "~" _
                            & CStr(CLng(.CondOp2)) & "~" & EscapeLayoutToken(.CondVal2)
                    ElseIf .HasValueSet Then
                        If .AllowedSetCount > 0 Then
                            fKind = "2"
                            Dim vsArr() As String: ReDim vsArr(0 To .AllowedSetCount - 1)
                            Dim vi As Long
                            For vi = 0 To .AllowedSetCount - 1
                                vsArr(vi) = EscapeLayoutToken(.AllowedValues(vi))
                            Next vi
                            fPayload = Join(vsArr, "~")
                        Else
                            fKind = "4"
                        End If
                    ElseIf LenB(.FilterText) > 0 Then
                        fKind = "1"
                        fPayload = EscapeLayoutToken(.FilterText)
                    End If
                End If
                cParts(c) = IIf(.Visible, "1", "0") & ":" & wStr & ":" & flxStr & ":" _
                    & CStr(CLng(.SummaryType)) & ":" & EscapeLayoutToken(.SummaryText) & ":" _
                    & fKind & ":" & fPayload
            End With
        Next c
        secs(3) = Join(cParts, ";")
    End If
    SaveLayout = Join(secs, "|")
End Function

Public Function LoadLayout(ByVal LayoutState As String _
                         , Optional ByVal ApplyFilters As Boolean = True _
                         , Optional ByVal ApplySort As Boolean = True) As Boolean
    Dim raw As String: raw = Trim$(LayoutState)
    If LenB(raw) < 5 Then Exit Function
    Dim secs() As String: secs = Split(raw, "|")
    If UBound(secs) < 3 Then Exit Function
    If secs(0) <> "CLB1" Then Exit Function
    '
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    CaptureTrackedActiveSrc
    Me.BeginUpdate
    On Error GoTo LoadLayFail
    '
    Dim needProj As Boolean, filtersChanged As Boolean, visChanged As Boolean
    Dim hasExplicitSum As Boolean, explicitSumVal As Boolean
    ' 1. Global toggles
    If LenB(secs(1)) > 0 Then
        Dim kvList() As String: kvList = Split(secs(1), ";")
        Dim k As Long, eqPos As Long, kName As String, kVal As String
        For k = 0 To UBound(kvList)
            eqPos = InStr(1, kvList(k), "=", vbBinaryCompare)
            If eqPos > 1 Then
                kName = Left$(kvList(k), eqPos - 1)
                kVal = Mid$(kvList(k), eqPos + 1)
                Select Case kName
                    Case "frz"
                        If IsNumeric(kVal) Then m_frozenColumns = ClampLng(CLng(Val(kVal)), 0, MaxLng(0, m_colCount - 1))
                    Case "grd"
                        If IsNumeric(kVal) Then m_gridLines = ClampLng(CLng(Val(kVal)), lbGridNone, lbGridBoth)
                    Case "zeb"
                        m_useAltRowColor = (kVal = "1")
                    Case "hdr"
                        m_showHeaders = (kVal = "1")
                    Case "flt"
                        m_showFilters = (kVal = "1")
                    Case "ftr"
                        m_showFooter = (kVal = "1")
                    Case "tbr"
                        m_showToolbar = (kVal = "1")
                    Case "gut"
                        m_showRowSelector = (kVal = "1")
                    Case "sum"
                        hasExplicitSum = True
                        explicitSumVal = (kVal = "1")
                    Case "gf"
                        If ApplyFilters Then
                            Dim newGf As String: newGf = UnescapeLayoutToken(kVal)
                            If m_globalFilter <> newGf Then
                                m_globalFilter = newGf
                                SyncSearchBoxText
                                needProj = True
                                filtersChanged = True
                            End If
                        End If
                End Select
            End If
        Next k
    End If
    '
    ' 2. Sort rules
    If ApplySort Then
        Erase m_sortRules
        m_sortCount = 0
        m_canNarrowPrev = False
        needProj = True
        If LenB(secs(2)) > 0 Then
            Dim sItems() As String: sItems = Split(secs(2), ",")
            Dim si As Long, sp() As String, sCol As Long, sDir As Long
            For si = 0 To UBound(sItems)
                sp = Split(sItems(si), ":")
                If UBound(sp) >= 1 Then
                    If IsNumeric(sp(0)) And IsNumeric(sp(1)) Then
                        sCol = CLng(Val(sp(0)))
                        sDir = CLng(Val(sp(1)))
                        If sCol >= 0 And sCol < m_colCount And (sDir = 1 Or sDir = -1) Then
                            ReDim Preserve m_sortRules(0 To m_sortCount)
                            m_sortRules(m_sortCount).Col = sCol
                            m_sortRules(m_sortCount).Direction = sDir
                            m_sortCount = m_sortCount + 1
                        End If
                    End If
                End If
            Next si
        End If
    End If
    '
    ' 3. Per-column state
    If LenB(secs(3)) > 0 And m_colCount > 0 Then
        Dim cItems() As String: cItems = Split(secs(3), ";")
        Dim cMax As Long: cMax = MinLng(UBound(cItems), m_colCount - 1)
        Dim ci As Long, cp() As String, visAny As Boolean
        For ci = 0 To cMax
            cp = Split(cItems(ci), ":")
            If UBound(cp) >= 6 Then
                Dim wantVis As Boolean: wantVis = (cp(0) = "1")
                Dim wantW As Single: wantW = CSng(Val(cp(1)))
                Dim wantFlx As Single: wantFlx = CSng(Val(cp(2)))
                If m_cols(ci).Visible <> wantVis Then visChanged = True
                m_cols(ci).Visible = wantVis
                If wantVis Then
                    visAny = True
                    m_cols(ci).FlexWeight = MaxSng(0!, wantFlx)
                    If wantW >= MIN_COL_WIDTH_PT Then
                        m_cols(ci).Width = SnapX(wantW)
                    ElseIf m_cols(ci).Width < MIN_COL_WIDTH_PT Then
                        m_cols(ci).Width = SnapX(65!)
                    End If
                Else
                    If wantFlx >= 0! Then m_cols(ci).FlexWeight = wantFlx
                    If wantW >= MIN_COL_WIDTH_PT Then m_cols(ci).Width = SnapX(wantW)
                End If
                If IsNumeric(cp(3)) Then
                    m_cols(ci).SummaryType = ClampLng(CLng(Val(cp(3))), lbSumNone, lbSumCustom)
                End If
                m_cols(ci).SummaryText = UnescapeLayoutToken(cp(4))
                '
                If ApplyFilters Then
                    ResetColumnFilterSpec ci
                    needProj = True
                    filtersChanged = True
                    Select Case cp(5)
                        Case "1"
                            m_cols(ci).FilterText = UnescapeLayoutToken(cp(6))
                            If LenB(Trim$(m_cols(ci).FilterText)) > 0 Then
                                TryHydrateCondFromExpr ci, Trim$(m_cols(ci).FilterText)
                            End If
                        Case "2"
                            m_cols(ci).HasValueSet = True
                            If LenB(cp(6)) = 0 Then
                                Dim blankOnly(0 To 0) As String
                                blankOnly(0) = vbNullString
                                m_cols(ci).AllowedSetCount = 1
                                m_cols(ci).AllowedValues = blankOnly
                                m_cols(ci).ValueSetSummary = "(Blanks)"
                            Else
                                Dim rawVs() As String: rawVs = Split(cp(6), "~")
                                Dim vCnt As Long: vCnt = UBound(rawVs) + 1
                                Dim cleanVs() As String: ReDim cleanVs(0 To vCnt - 1)
                                Dim vj As Long
                                For vj = 0 To vCnt - 1
                                    cleanVs(vj) = UnescapeLayoutToken(rawVs(vj))
                                Next vj
                                If vCnt > 1 Then
                                    Dim auxV() As String: ReDim auxV(0 To vCnt - 1)
                                    SortStringsBinary cleanVs, 0, vCnt - 1, auxV
                                End If
                                m_cols(ci).AllowedSetCount = vCnt
                                m_cols(ci).AllowedValues = cleanVs
                                If vCnt = 1 Then
                                    m_cols(ci).ValueSetSummary = IIf(LenB(cleanVs(0)) = 0, "(Blanks)", cleanVs(0))
                                Else
                                    m_cols(ci).ValueSetSummary = "(" & CStr(vCnt) & " selected)"
                                End If
                            End If
                            m_colFilterRev = m_colFilterRev + 1
                        Case "4"
                            m_cols(ci).HasValueSet = True
                            m_cols(ci).AllowedSetCount = 0
                            m_cols(ci).ValueSetSummary = "(None)"
                            m_colFilterRev = m_colFilterRev + 1
                        Case "3"
                            Dim cfParts() As String: cfParts = Split(cp(6), "~")
                            If UBound(cfParts) >= 5 Then
                                With m_cols(ci)
                                    .HasCondFilter = True
                                    .CondDataKind = ClampLng(CLng(Val(cfParts(0))), cfkText, cfkBoolean)
                                    .CondOp1 = ClampLng(CLng(Val(cfParts(1))), copNone, copBetweenPreset)
                                    .CondVal1 = UnescapeLayoutToken(cfParts(2))
                                    .CondJoinOr = (cfParts(3) = "1")
                                    .CondOp2 = ClampLng(CLng(Val(cfParts(4))), copNone, copBetweenPreset)
                                    .CondVal2 = UnescapeLayoutToken(cfParts(5))
                                    If .CondOp2 <> copNone And LenB(.CondVal2) > 0 Then
                                        .CondSummary = FormatSingleClauseSummary(.CondDataKind, .CondOp1, .CondVal1) _
                                            & IIf(.CondJoinOr, " Or ", " And ") _
                                            & FormatSingleClauseSummary(.CondDataKind, .CondOp2, .CondVal2)
                                    Else
                                        .CondSummary = FormatSingleClauseSummary(.CondDataKind, .CondOp1, .CondVal1)
                                    End If
                                End With
                                m_colFilterRev = m_colFilterRev + 1
                            End If
                    End Select
                End If
            End If
        Next ci
        ' Ensure at least 1 column remains visible, then sanitize hidden columns in Pass 2
        If Not visAny Then
            For ci = cMax + 1 To m_colCount - 1
                If m_cols(ci).Visible And m_cols(ci).Width > 0! Then visAny = True: Exit For
            Next ci
            If Not visAny Then
                m_cols(0).Visible = True
                If m_cols(0).Width < MIN_COL_WIDTH_PT Then m_cols(0).Width = SnapX(75!)
            End If
        End If
        For ci = 0 To cMax
            If Not m_cols(ci).Visible Then SanitizeHiddenColumn ci
        Next ci
    End If
    '
    If visChanged And LenB(Trim$(m_globalFilter)) > 0 Then
        needProj = True
        filtersChanged = True
    End If
    If hasExplicitSum Then
        m_showSummaryRow = explicitSumVal
    Else
        SyncSummaryRowVisibilityFromCols
    End If
    InvalidateAllSearchCache
    If filtersChanged Then m_dirtyFilterEvent = True
    RequestRefresh DataChanged:=needProj, LayoutChanged:=True
    Me.EndUpdate
    LoadLayout = True
    Exit Function
LoadLayFail:
    Dim llErrNum As Long: llErrNum = Err.Number
    Dim llErrSrc As String: llErrSrc = Err.Source
    Dim llErrDesc As String: llErrDesc = Err.Description
    Me.EndUpdate
    Err.Raise llErrNum, llErrSrc, llErrDesc
End Function

'===============================================================================
' Appearance, Geometry, Padding & Declarative Styling
'===============================================================================
#If Mac Then
#Else
Public Property Get Font() As stdole.StdFont
    Set Font = m_font
End Property
#End If

Public Sub SetFont(Optional ByVal FontName As Variant _
                 , Optional ByVal FontSize As Variant _
                 , Optional ByVal Bold As Variant _
                 , Optional ByVal Italic As Variant)
    Dim nextName As String: nextName = m_fontName
    Dim nextSize As Single: nextSize = m_fontSize
    Dim nextBold As Boolean: nextBold = m_fontBold
    Dim nextItalic As Boolean: nextItalic = m_fontItalic
    If Not IsMissing(FontName) Then nextName = CStr(FontName)
    If Not IsMissing(FontSize) Then
        nextSize = CSng(FontSize)
        If nextSize <= 0! Then Err.Raise 380, TypeName(Me) & ".SetFont", "FontSize must be positive."
    End If
    If Not IsMissing(Bold) Then nextBold = CBool(Bold)
    If Not IsMissing(Italic) Then nextItalic = CBool(Italic)
    '
    On Error GoTo SetFontFail
    m_suppressFontEvent = True
    m_fontName = nextName
    m_fontSize = nextSize
    m_fontBold = nextBold
    m_fontItalic = nextItalic
    #If Mac Then
    #Else
        m_font.Name = m_fontName
        m_font.Size = m_fontSize
        m_font.Bold = m_fontBold
        m_font.Italic = m_fontItalic
    #End If
    m_suppressFontEvent = False
    ApplyFontChange
    Exit Sub
SetFontFail:
    Dim sfErrNum As Long: sfErrNum = Err.Number
    Dim sfErrSrc As String: sfErrSrc = Err.Source
    Dim sfErrDesc As String: sfErrDesc = Err.Description
    m_suppressFontEvent = False
    Err.Raise sfErrNum, sfErrSrc, sfErrDesc
End Sub

Public Property Get RowHeight() As Single
    RowHeight = m_rowHeight
End Property

Public Property Let RowHeight(ByVal Value As Single)
    If Value <= 0! Then
        m_autoRowHeight = True
        RecalcRowHeightFromFont
    Else
        m_autoRowHeight = False
        m_rowHeight = MaxSng(SnapY(10!), SnapY(Value))
    End If
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get HeaderHeight() As Single
    HeaderHeight = m_headerHeight
End Property

Public Property Let HeaderHeight(ByVal Value As Single)
    If Value < 12! Then Value = 12!
    m_headerHeight = SnapY(Value)
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Sub SetPadding(Optional ByVal LeftPt As Single = 4.5! _
                    , Optional ByVal TopPt As Single = 2.25! _
                    , Optional ByVal RightPt As Single = 4.5! _
                    , Optional ByVal BottomPt As Single = 2.25!)
    m_padLeft = SnapX(IIf(LeftPt < 0!, 0!, LeftPt))
    m_padTop = SnapY(IIf(TopPt < 0!, 0!, TopPt))
    m_padRight = SnapX(IIf(RightPt < 0!, 0!, RightPt))
    m_padBottom = SnapY(IIf(BottomPt < 0!, 0!, BottomPt))
    If m_autoRowHeight Then RecalcRowHeightFromFont
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Sub

Public Property Get GridLines() As lbGridLines
    GridLines = m_gridLines
End Property

Public Property Let GridLines(ByVal Value As lbGridLines)
    If m_gridLines = Value Then Exit Property
    m_gridLines = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get GridLineColor() As Long
    GridLineColor = m_gridLineColor
End Property

Public Property Let GridLineColor(ByVal Value As Long)
    m_gridLineColor = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get BackColor() As Long
    BackColor = m_backColor
End Property

Public Property Let BackColor(ByVal Value As Long)
    m_backColor = Value
    If m_isInitialized Then
        m_hostFrame.BackColor = Value
        m_bodyFrame.BackColor = Value
        m_frozenBodyFrame.BackColor = Value
        If m_ctxMenuBuilt And Not m_ctxMenuFrame Is Nothing Then m_ctxMenuFrame.BackColor = Value
        If m_clrPickBuilt And Not m_clrPickFrame Is Nothing Then m_clrPickFrame.BackColor = Value
    End If
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get AlternateRowColor() As Long
    AlternateRowColor = IIf(m_useAltRowColor, m_altRowColor, -1)
End Property

Public Property Let AlternateRowColor(ByVal Value As Long)
    If Value = -1 Then
        m_useAltRowColor = False
    Else
        m_useAltRowColor = True
        m_altRowColor = Value
    End If
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get ForeColor() As Long
    ForeColor = m_foreColor
End Property

Public Property Let ForeColor(ByVal Value As Long)
    m_foreColor = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get HeaderBackColor() As Long
    HeaderBackColor = m_headerBackColor
End Property

Public Property Let HeaderBackColor(ByVal Value As Long)
    m_headerBackColor = Value
    If m_isInitialized Then
        m_headerBg.BackColor = Value
        m_headerFrame.BackColor = Value
        m_frozenHeaderFrame.BackColor = Value
        m_frozenBottomFiller.BackColor = Value
        If m_summaryBuilt Then
            m_summaryBg.BackColor = Value
            m_summaryFrame.BackColor = Value
            m_frozenSummaryFrame.BackColor = Value
            m_summaryCornerBg.BackColor = Value
        End If
    End If
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get HeaderForeColor() As Long
    HeaderForeColor = m_headerForeColor
End Property

Public Property Let HeaderForeColor(ByVal Value As Long)
    m_headerForeColor = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get SelectionColor() As Long
    SelectionColor = m_selectionColor
End Property

Public Property Let SelectionColor(ByVal Value As Long)
    m_selectionColor = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get SelectionForeColor() As Long
    SelectionForeColor = m_selectionForeColor
End Property

Public Property Let SelectionForeColor(ByVal Value As Long)
    m_selectionForeColor = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get HoverColor() As Long
    HoverColor = IIf(m_useHoverColor, m_hoverColor, -1)
End Property

Public Property Let HoverColor(ByVal Value As Long)
    If Value = -1 Then
        m_useHoverColor = False
        m_hoverViewRow = -1
    Else
        m_useHoverColor = True
        m_hoverColor = Value
    End If
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Property

Public Property Get ShowToolbar() As Boolean
    ShowToolbar = m_showToolbar
End Property

Public Property Let ShowToolbar(ByVal Value As Boolean)
    If m_showToolbar = Value Then Exit Property
    m_showToolbar = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get ToolbarItems() As lbToolbarItems
    ToolbarItems = m_toolbarItems
End Property

Public Property Let ToolbarItems(ByVal Value As lbToolbarItems)
    If m_toolbarItems = Value Then Exit Property
    m_toolbarItems = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get ShowFooter() As Boolean
    ShowFooter = m_showFooter
End Property

Public Property Let ShowFooter(ByVal Value As Boolean)
    If m_showFooter = Value Then Exit Property
    m_showFooter = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get ShowSummaryRow() As Boolean
    ShowSummaryRow = m_showSummaryRow
End Property

Public Property Let ShowSummaryRow(ByVal Value As Boolean)
    If m_showSummaryRow = Value Then Exit Property
    m_showSummaryRow = Value
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Sub SetColumnSummary(ByVal Col As Long _
                          , ByVal SummaryType As lbSummaryType _
                          , Optional ByVal CustomText As String = vbNullString)
    CheckColBounds Col, "SetColumnSummary"
    Dim prevShow As Boolean: prevShow = m_showSummaryRow
    Dim prevHasAny As Boolean: prevHasAny = HasAnyColumnSummary()
    m_cols(Col).SummaryType = SummaryType
    m_cols(Col).SummaryText = CustomText
    Dim nowHasAny As Boolean: nowHasAny = HasAnyColumnSummary()
    If SummaryType <> lbSumNone Then
        m_showSummaryRow = True
    ElseIf Not nowHasAny Then
        m_showSummaryRow = False
    End If
    RequestRefresh DataChanged:=False _
                 , LayoutChanged:=(m_showSummaryRow <> prevShow Or m_showSummaryRow Or nowHasAny <> prevHasAny)
End Sub

Public Function GetColumnSummary(ByVal Col As Long) As lbSummaryType
    CheckColBounds Col, "GetColumnSummary"
    GetColumnSummary = m_cols(Col).SummaryType
End Function

Public Function GetColumnSummaryValue(ByVal Col As Long) As Variant
    CheckColBounds Col, "GetColumnSummaryValue"
    EnsureProjectionCurrent
    Dim dispDummy As String
    GetColumnSummaryValue = ComputeColumnSummaryInternal(Col, False, dispDummy)
End Function

Public Sub ClearSummaries()
    Dim c As Long, hadAny As Boolean
    hadAny = m_showSummaryRow
    For c = 0 To m_colCount - 1
        If m_cols(c).SummaryType <> lbSumNone Or LenB(m_cols(c).SummaryText) > 0 Then
            m_cols(c).SummaryType = lbSumNone
            m_cols(c).SummaryText = vbNullString
            hadAny = True
        End If
    Next c
    m_showSummaryRow = False
    If hadAny Then RequestRefresh DataChanged:=False, LayoutChanged:=True
End Sub

Public Property Get EmptyText() As String
    EmptyText = m_emptyText
End Property

Public Property Let EmptyText(ByVal Value As String)
    m_emptyText = Value
    If m_isInitialized Then m_emptyLabel.Caption = Value
End Property

Public Property Get Enabled() As Boolean
    Enabled = m_enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
    m_enabled = Value
    If Not Value Then
        If m_inputState.Active Then CancelActiveInput False
        CloseAllPopups
    End If
    If m_isInitialized Then m_hostFrame.Enabled = Value
End Property

Public Property Get EnableContextMenu() As Boolean
    EnableContextMenu = m_enableContextMenu
End Property

Public Property Let EnableContextMenu(ByVal Value As Boolean)
    m_enableContextMenu = Value
    If Not Value And m_ctxMenuOpen Then CloseContextMenu
End Property

Public Sub AddContextMenuItem(ByVal ActionKey As String _
                            , ByVal Caption As String _
                            , Optional ByVal BeginGroup As Boolean = False _
                            , Optional ByVal ShortcutText As String = vbNullString)
    If LenB(Caption) = 0 Or m_ctxItemCount >= CTX_MENU_MAX_ITEMS Then Exit Sub
    AppendContextMenuEntry ActionKey, Caption, BeginGroup, ShortcutText
End Sub

Public Property Get Locked() As Boolean
    Locked = m_locked
End Property

Public Property Let Locked(ByVal Value As Boolean)
    m_locked = Value
    If Value Then
        CancelActiveInput False
        If m_clrPickOpen Then CloseColorPicker
    End If
End Property

Public Property Get Visible() As Boolean
    If m_isInitialized Then Visible = m_hostFrame.Visible Else Visible = True
End Property

Public Property Let Visible(ByVal Value As Boolean)
    If Not Value Then
        If m_inputState.Active Then CancelActiveInput True
        CloseAllPopups
    End If
    If m_isInitialized Then m_hostFrame.Visible = Value
End Property

Public Property Get Left() As Single
    If m_isInitialized Then Left = m_hostFrame.Left
End Property

Public Property Let Left(ByVal Value As Single)
    If m_isInitialized Then m_hostFrame.Left = SnapX(Value)
End Property

Public Property Get Top() As Single
    If m_isInitialized Then Top = m_hostFrame.Top
End Property

Public Property Let Top(ByVal Value As Single)
    If m_isInitialized Then m_hostFrame.Top = SnapY(Value)
End Property

Public Property Get Width() As Single
    If m_isInitialized Then Width = m_hostFrame.Width
End Property

Public Property Let Width(ByVal Value As Single)
    If Not m_isInitialized Then Exit Property
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    m_hostFrame.Width = SnapX(Value)
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Property Get Height() As Single
    If m_isInitialized Then Height = m_hostFrame.Height
End Property

Public Property Let Height(ByVal Value As Single)
    If Not m_isInitialized Then Exit Property
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    m_hostFrame.Height = SnapY(Value)
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Property

Public Sub Move(ByVal LeftPt As Single _
              , ByVal TopPt As Single _
              , Optional ByVal WidthPt As Single = -1! _
              , Optional ByVal HeightPt As Single = -1!)
    If Not m_isInitialized Then Exit Sub
    m_hostFrame.Left = SnapX(LeftPt)
    m_hostFrame.Top = SnapY(TopPt)
    Dim sizeChanged As Boolean
    If WidthPt > 0! Then
        m_hostFrame.Width = SnapX(WidthPt)
        sizeChanged = True
    End If
    If HeightPt > 0! Then
        m_hostFrame.Height = SnapY(HeightPt)
        sizeChanged = True
    End If
    If sizeChanged Then
        If m_inputState.Active Then CancelActiveInput True
        If m_fltDropOpen Then CloseFilterDropdown
        If m_ctxMenuOpen Then CloseContextMenu
        If m_clrPickOpen Then CloseColorPicker
        RequestRefresh DataChanged:=False, LayoutChanged:=True
    End If
End Sub

Public Property Get BorderStyle() As MSForms.fmBorderStyle
    If m_isInitialized Then BorderStyle = m_hostFrame.BorderStyle
End Property

Public Property Let BorderStyle(ByVal Value As MSForms.fmBorderStyle)
    If m_isInitialized Then
        m_hostFrame.BorderStyle = Value
        RequestRefresh DataChanged:=False, LayoutChanged:=True
    End If
End Property

Public Property Get BorderColor() As Long
    If m_isInitialized Then BorderColor = m_hostFrame.BorderColor
End Property

Public Property Let BorderColor(ByVal Value As Long)
    If m_isInitialized Then m_hostFrame.BorderColor = Value
End Property

Public Property Get SpecialEffect() As MSForms.fmSpecialEffect
    If m_isInitialized Then SpecialEffect = m_hostFrame.SpecialEffect
End Property

Public Property Let SpecialEffect(ByVal Value As MSForms.fmSpecialEffect)
    If m_isInitialized Then
        m_hostFrame.SpecialEffect = Value
        RequestRefresh DataChanged:=False, LayoutChanged:=True
    End If
End Property

Public Property Get Tag() As String
    Tag = m_tag
End Property

Public Property Let Tag(ByVal Value As String)
    m_tag = Value
End Property

' Declarative Per-Cell & Per-Row Styling (Keyed by SourceRow so styles survive Sort/Filter!)
Public Sub SetCellStyle(ByVal SourceRow As Long _
                      , ByVal Col As Long _
                      , Optional ByVal BackColor As Variant _
                      , Optional ByVal ForeColor As Variant _
                      , Optional ByVal Bold As Variant _
                      , Optional ByVal Italic As Variant _
                      , Optional ByVal SwatchColor As Variant)
    If SourceRow < 0 Or SourceRow >= m_totalRows Then
        Err.Raise 381, TypeName(Me) & ".SetCellStyle", "SourceRow out of range."
    End If
    CheckColBounds Col, "SetCellStyle"
    '
    Dim idx As Long: idx = FindOrCreateCellStyleIndex(SourceRow, Col)
    With m_cellStyles(idx).Style
        If Not IsMissing(BackColor) Then
            .HasBackColor = Not (IsNull(BackColor) Or IsEmpty(BackColor))
            If .HasBackColor Then .BackColor = CLng(BackColor)
        End If
        If Not IsMissing(ForeColor) Then
            .HasForeColor = Not (IsNull(ForeColor) Or IsEmpty(ForeColor))
            If .HasForeColor Then .ForeColor = CLng(ForeColor)
        End If
        If Not IsMissing(Bold) Then
            .HasBold = Not (IsNull(Bold) Or IsEmpty(Bold))
            If .HasBold Then .Bold = CBool(Bold)
        End If
        If Not IsMissing(Italic) Then
            .HasItalic = Not (IsNull(Italic) Or IsEmpty(Italic))
            If .HasItalic Then .Italic = CBool(Italic)
        End If
        If Not IsMissing(SwatchColor) Then
            .HasSwatchColor = Not (IsNull(SwatchColor) Or IsEmpty(SwatchColor))
            If .HasSwatchColor Then .SwatchColor = CLng(SwatchColor)
        End If
    End With
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Sub

Public Sub SetRowStyle(ByVal SourceRow As Long _
                     , Optional ByVal BackColor As Variant _
                     , Optional ByVal ForeColor As Variant _
                     , Optional ByVal Bold As Variant _
                     , Optional ByVal Italic As Variant)
    If SourceRow < 0 Or SourceRow >= m_totalRows Then
        Err.Raise 381, TypeName(Me) & ".SetRowStyle", "SourceRow out of range."
    End If
    m_hasRowStyles = True
    With m_rowStyles(SourceRow)
        If Not IsMissing(BackColor) Then
            .HasBackColor = Not (IsNull(BackColor) Or IsEmpty(BackColor))
            If .HasBackColor Then .BackColor = CLng(BackColor)
        End If
        If Not IsMissing(ForeColor) Then
            .HasForeColor = Not (IsNull(ForeColor) Or IsEmpty(ForeColor))
            If .HasForeColor Then .ForeColor = CLng(ForeColor)
        End If
        If Not IsMissing(Bold) Then
            .HasBold = Not (IsNull(Bold) Or IsEmpty(Bold))
            If .HasBold Then .Bold = CBool(Bold)
        End If
        If Not IsMissing(Italic) Then
            .HasItalic = Not (IsNull(Italic) Or IsEmpty(Italic))
            If .HasItalic Then .Italic = CBool(Italic)
        End If
    End With
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Sub

Public Sub ClearStyles()
    Erase m_cellStyles
    m_cellStyleCount = 0
    m_cellStyleCap = 0
    If m_rowCap > 0 Then
        ReDim m_rowStyles(0 To m_rowCap - 1)
    End If
    m_hasRowStyles = False
    RequestRefresh DataChanged:=False, LayoutChanged:=False
End Sub

'===============================================================================
' Projection Engine: Fast Binary-Cached Search, Precompiled Filters & MergeSort
'===============================================================================
Private Sub InvalidateAllSearchCache()
    m_searchCacheAllocated = False
    m_dispCacheAllocated = False
    m_canNarrowPrev = False
End Sub

Private Sub InvalidateRowSearch(ByVal srcRow As Long)
    If m_searchCacheAllocated Then
        If srcRow >= 0 And srcRow < m_searchRowCap Then
            m_rowSearchValid(srcRow) = False
        End If
    End If
    If m_dispCacheAllocated Then
        If srcRow >= 0 And srcRow < m_dispCacheRowCap Then
            Dim dc As Long
            For dc = 0 To m_dispCacheCols - 1
                m_dispState(dc, srcRow) = 0
            Next dc
        End If
    End If
    m_canNarrowPrev = False
End Sub

Private Sub InvalidateCellDisplayAndSearch(ByVal srcRow As Long, ByVal colIdx As Long)
    If m_cols(colIdx).ColType <> lbColCheckBox And m_cols(colIdx).ColType <> lbColColorSwatch Then
        If m_searchCacheAllocated Then
            If srcRow >= 0 And srcRow < m_searchRowCap Then m_rowSearchValid(srcRow) = False
        End If
    End If
    If m_dispCacheAllocated Then
        If srcRow >= 0 And srcRow < m_dispCacheRowCap And colIdx >= 0 And colIdx < m_dispCacheCols Then
            m_dispState(colIdx, srcRow) = 0
        End If
    End If
    m_canNarrowPrev = False
End Sub

Private Function EnsureDisplayCache() As Boolean
    If m_totalRows <= 0 Or m_colCount <= 0 Then Exit Function
    If CDbl(m_colCount) * CDbl(m_totalRows) > CDbl(MAX_DISP_CACHE_CELLS) Then Exit Function
    If Not m_dispCacheAllocated Or m_dispCacheCols <> m_colCount Then
        Dim initCap As Long: initCap = MaxLng(16, m_totalRows)
        If CDbl(m_colCount) * CDbl(initCap) > CDbl(MAX_DISP_CACHE_CELLS) Then initCap = m_totalRows
        ReDim m_dispText(0 To m_colCount - 1, 0 To initCap - 1)
        ReDim m_dispState(0 To m_colCount - 1, 0 To initCap - 1)
        ReDim m_dispBadgeColor(0 To m_colCount - 1, 0 To initCap - 1)
        m_dispCacheCols = m_colCount
        m_dispCacheRowCap = initCap
        m_dispCacheAllocated = True
    ElseIf m_totalRows > m_dispCacheRowCap Then
        Dim nextCap As Long: nextCap = MaxLng(m_totalRows, m_dispCacheRowCap * 2)
        If CDbl(m_colCount) * CDbl(nextCap) > CDbl(MAX_DISP_CACHE_CELLS) Then nextCap = m_totalRows
        ReDim Preserve m_dispText(0 To m_dispCacheCols - 1, 0 To nextCap - 1)
        ReDim Preserve m_dispState(0 To m_dispCacheCols - 1, 0 To nextCap - 1)
        ReDim Preserve m_dispBadgeColor(0 To m_dispCacheCols - 1, 0 To nextCap - 1)
        m_dispCacheRowCap = nextCap
    End If
    EnsureDisplayCache = True
End Function

Private Sub EnsureSearchCacheCapacity()
    If m_totalRows <= 0 Then Exit Sub
    If Not m_searchCacheAllocated Then
        Dim initSCap As Long: initSCap = MaxLng(16, m_totalRows)
        ReDim m_rowSearchCache(0 To initSCap - 1)
        ReDim m_rowSearchValid(0 To initSCap - 1)
        m_searchRowCap = initSCap
        m_searchCacheAllocated = True
    ElseIf m_totalRows > m_searchRowCap Then
        Dim nextSCap As Long: nextSCap = MaxLng(m_totalRows, m_searchRowCap * 2)
        ReDim Preserve m_rowSearchCache(0 To nextSCap - 1)
        ReDim Preserve m_rowSearchValid(0 To nextSCap - 1)
        m_searchRowCap = nextSCap
    End If
End Sub

Private Function GetCachedCellDisplay(ByVal srcRow As Long, ByVal colIdx As Long) As String
    Dim rawVal As Variant: rawVal = m_data(colIdx, srcRow)
    If IsEmpty(rawVal) Or IsNull(rawVal) Then Exit Function
    If m_cols(colIdx).ColType = lbColCheckBox Then
        If IsError(rawVal) Then
            GetCachedCellDisplay = FormatErrorVariant(rawVal)
        Else
            Dim bVal As Boolean
            If IsNumeric(rawVal) Or VarType(rawVal) = vbBoolean Then bVal = CBool(rawVal)
            GetCachedCellDisplay = IIf(bVal, "True", "False")
        End If
        Exit Function
    End If
    If EnsureDisplayCache() Then
        If m_dispState(colIdx, srcRow) = 0 Then
            If m_cols(colIdx).ColType = lbColColorBadge Then
                Dim rawBCol As Long, rawHasB As Boolean
                ParseBadgeValue rawVal, False, 0, rawBCol, m_dispText(colIdx, srcRow), rawHasB
                m_dispBadgeColor(colIdx, srcRow) = rawBCol
                m_dispState(colIdx, srcRow) = IIf(rawHasB, 2, 1)
            Else
                m_dispText(colIdx, srcRow) = FormatCellValue(rawVal, colIdx)
                m_dispState(colIdx, srcRow) = 1
            End If
        End If
        GetCachedCellDisplay = m_dispText(colIdx, srcRow)
        Exit Function
    End If
    GetCachedCellDisplay = GetCellFilterDisplay(rawVal, colIdx)
End Function

Private Function GetRowSearchBlob(ByVal srcRow As Long) As String
    If m_rowSearchValid(srcRow) Then
        GetRowSearchBlob = m_rowSearchCache(srcRow)
        Exit Function
    End If
    '
    If m_colCount <> m_searchPartsCap Then
        ReDim m_searchPartsBuf(0 To m_colCount - 1)
        m_searchPartsCap = m_colCount
    End If
    '
    Dim c As Long, hasAny As Boolean, sCell As String
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).ColType <> lbColColorSwatch And m_cols(c).ColType <> lbColCheckBox Then
            sCell = GetCachedCellDisplay(srcRow, c)
            m_searchPartsBuf(c) = sCell
            If LenB(sCell) > 0 Then hasAny = True
        Else
            m_searchPartsBuf(c) = vbNullString
        End If
    Next c
    '
    Dim joined As String
    If hasAny Then joined = LCase$(Join(m_searchPartsBuf, vbTab))
    m_rowSearchCache(srcRow) = joined
    m_rowSearchValid(srcRow) = True
    GetRowSearchBlob = joined
End Function

Private Sub ResetColumnFilterSpec(ByVal Col As Long)
    With m_cols(Col)
        .FilterText = vbNullString
        .HasValueSet = False
        .AllowedSetCount = 0
        Erase .AllowedValues
        .ValueSetSummary = vbNullString
        .HasCondFilter = False
        .CondOp1 = copNone
        .CondVal1 = vbNullString
        .CondJoinOr = False
        .CondOp2 = copNone
        .CondVal2 = vbNullString
        .CondSummary = vbNullString
    End With
    m_colFilterRev = m_colFilterRev + 1
End Sub

Private Function IsColumnFiltered(ByVal Col As Long) As Boolean
    With m_cols(Col)
        IsColumnFiltered = (.HasValueSet Or .HasCondFilter Or LenB(Trim$(.FilterText)) > 0)
    End With
End Function

Private Function EscapeLikeBrackets(ByRef pat As String) As String
    If InStr(1, pat, "[", vbBinaryCompare) > 0 Then
        EscapeLikeBrackets = Replace(pat, "[", "[[]")
    Else
        EscapeLikeBrackets = pat
    End If
End Function

Private Function CompileSingleClause(ByVal Col As Long _
                                   , ByVal dKind As ColFilterDataKind _
                                   , ByVal op As CondOpCode _
                                   , ByRef rawExpr As String _
                                   , ByRef outClause As CompiledClause) As Boolean
    outClause.IsValid = False
    If op = copNone Then Exit Function
    Dim trimmed As String: trimmed = Trim$(rawExpr)
    If LenB(trimmed) = 0 And dKind <> cfkText Then Exit Function
    '
    outClause.Op = op
    outClause.DataKind = dKind
    '
    Select Case dKind
        Case cfkNumber
            Dim parsedNum As Double
            If Not TryParseFilterNumber(trimmed, m_cols(Col).NumberFormat, parsedNum) Then Exit Function
            outClause.RhsNum = parsedNum
            outClause.IsValid = True
        '
        Case cfkDate
            If Not IsDate(trimmed) Then Exit Function
            outClause.RhsDate = CDate(trimmed)
            outClause.IsValid = True
        '
        Case Else
            outClause.RhsLower = LCase$(trimmed)
            outClause.LenRhs = Len(outClause.RhsLower)
            outClause.IsValid = True
    End Select
    CompileSingleClause = outClause.IsValid
End Function

Private Function TryParseFilterNumber(ByRef txt As String, ByRef colFmt As String, ByRef outVal As Double) As Boolean
    Dim s As String: s = Trim$(txt)
    If LenB(s) = 0 Then Exit Function
    '
    Dim hadPct As Boolean
    If Right$(s, 1) = "%" Then
        hadPct = True
        s = Trim$(Left$(s, Len(s) - 1))
    End If
    s = Replace(s, "$", vbNullString)
    s = Replace(s, " ", vbNullString)
    s = Trim$(s)
    If LenB(s) = 0 Then Exit Function
    '
    ' Locale-smart separator normalization (handles both 1,234.56 and European 1.234,56 / 12,5)
    Dim lastDot As Long: lastDot = InStrRev(s, ".")
    Dim lastComma As Long: lastComma = InStrRev(s, ",")
    If lastDot > 0 And lastComma > 0 Then
        If lastComma > lastDot Then
            s = Replace(s, ".", vbNullString)
            s = Replace(s, ",", ".")
        Else
            s = Replace(s, ",", vbNullString)
        End If
    ElseIf lastComma > 0 Then
        Dim sysDec As String: sysDec = Mid$(Format$(0.5, "0.0"), 2, 1)
        Dim commaCnt As Long: commaCnt = Len(s) - Len(Replace(s, ",", vbNullString))
        If sysDec = "," And commaCnt = 1 Then
            s = Replace(s, ",", ".")
        ElseIf commaCnt = 1 And (Len(s) - lastComma) <> 3 Then
            s = Replace(s, ",", ".")
        Else
            s = Replace(s, ",", vbNullString)
        End If
    ElseIf lastDot > 0 Then
        Dim dotCnt As Long: dotCnt = Len(s) - Len(Replace(s, ".", vbNullString))
        If dotCnt > 1 Then s = Replace(s, ".", vbNullString)
    End If
    '
    Dim checkS As String: checkS = s
    If Left$(checkS, 1) = "+" Or Left$(checkS, 1) = "-" Then checkS = Mid$(checkS, 2)
    If LenB(checkS) = 0 Then Exit Function
    ' Validate invariant numeric syntax for Val()
    Dim k As Long, ch As Integer, seenDot As Boolean, seenExp As Boolean, seenDigit As Boolean
    For k = 1 To Len(checkS)
        ch = AscW(Mid$(checkS, k, 1))
        If ch >= 48 And ch <= 57 Then
            seenDigit = True
        ElseIf ch = 46 And Not seenDot And Not seenExp Then
            seenDot = True
        ElseIf (ch = 69 Or ch = 101 Or ch = 68 Or ch = 100) And seenDigit And Not seenExp And k < Len(checkS) Then
            seenExp = True
            Dim nxtCh As Integer: nxtCh = AscW(Mid$(checkS, k + 1, 1))
            If nxtCh = 43 Or nxtCh = 45 Then
                If k + 1 >= Len(checkS) Then Exit Function
                k = k + 1
            End If
        Else
            Exit Function
        End If
    Next k
    If Not seenDigit Then Exit Function
    '
    On Error Resume Next
    outVal = Val(Replace(Replace(s, "d", "E"), "D", "E"))
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    If hadPct And InStr(1, colFmt, "%", vbBinaryCompare) > 0 Then
        outVal = outVal / 100#
    End If
    TryParseFilterNumber = True
End Function

Private Function CompileColumnFilters(ByRef outFilters() As CompiledColFilter _
                                    , Optional ByVal excludeCol As Long = -1) As Long
    Dim cnt As Long, c As Long, expr As String
    ReDim outFilters(0 To m_colCount - 1)
    '
    For c = 0 To m_colCount - 1
        If c = excludeCol Then GoTo NextColCompile
        '
        If m_cols(c).HasCondFilter Then
            Dim cl1 As CompiledClause, cl2 As CompiledClause
            Dim ok1 As Boolean, ok2 As Boolean
            ok1 = CompileSingleClause(c, m_cols(c).CondDataKind, m_cols(c).CondOp1, m_cols(c).CondVal1, cl1)
            ok2 = CompileSingleClause(c, m_cols(c).CondDataKind, m_cols(c).CondOp2, m_cols(c).CondVal2, cl2)
            If ok1 Or ok2 Then
                With outFilters(cnt)
                    .Col = c
                    .OpKind = fltCustomCond
                    .NeedsFormat = (LenB(m_cols(c).NumberFormat) > 0 Or m_cols(c).ColType = lbColColorBadge)
                    If ok1 And ok2 Then
                        .Clause1 = cl1
                        .HasClause2 = True
                        .JoinOr = m_cols(c).CondJoinOr
                        .Clause2 = cl2
                    ElseIf ok1 Then
                        .Clause1 = cl1
                        .HasClause2 = False
                    Else
                        .Clause1 = cl2
                        .HasClause2 = False
                    End If
                End With
                cnt = cnt + 1
            End If
            GoTo NextColCompile
        End If
        '
        If m_cols(c).HasValueSet Then
            With outFilters(cnt)
                .Col = c
                .OpKind = fltValueSet
                .NeedsFormat = (LenB(m_cols(c).NumberFormat) > 0 Or m_cols(c).ColType = lbColColorBadge)
            End With
            cnt = cnt + 1
            GoTo NextColCompile
        End If
        '
        expr = Trim$(m_cols(c).FilterText)
        If LenB(expr) > 0 Then
            With outFilters(cnt)
                .Col = c
                .NeedsFormat = (LenB(m_cols(c).NumberFormat) > 0 Or m_cols(c).ColType = lbColColorBadge)
                '
                Dim opLen As Long: opLen = 0
                Dim cmpCode As Long: cmpCode = 0
                If Left$(expr, 2) = ">=" Then
                    cmpCode = 1: opLen = 2
                ElseIf Left$(expr, 2) = "<=" Then
                    cmpCode = 2: opLen = 2
                ElseIf Left$(expr, 2) = "<>" Then
                    cmpCode = 3: opLen = 2
                ElseIf Left$(expr, 1) = ">" Then
                    cmpCode = 4: opLen = 1
                ElseIf Left$(expr, 1) = "<" Then
                    cmpCode = 5: opLen = 1
                ElseIf Left$(expr, 1) = "=" Then
                    cmpCode = 6: opLen = 1
                End If
                '
                If opLen > 0 Then
                    Dim rhs As String: rhs = Trim$(Mid$(expr, opLen + 1))
                    If LenB(rhs) = 0 Then GoTo NextColCompile
                    .CmpOp = cmpCode
                    If IsNumeric(rhs) And Not (rhs Like "*[DdEe]*") Then
                        .OpKind = fltNumOp
                        .RhsNum = CDbl(rhs)
                    ElseIf IsDate(rhs) Then
                        .OpKind = fltDateOp
                        .RhsDate = CDate(rhs)
                    Else
                        ' Lexicographic text relational comparison (>, >=, <, <=, =, <>)
                        .OpKind = fltTextEq
                        .RhsLower = LCase$(rhs)
                    End If
                ElseIf InStr(1, expr, "*") > 0 Or InStr(1, expr, "?") > 0 Then
                    .OpKind = fltWildcard
                    .RhsLower = EscapeLikeBrackets(LCase$(expr))
                Else
                    .OpKind = fltSubstrBinary
                    .RhsLower = LCase$(expr)
                End If
            End With
            cnt = cnt + 1
        End If
NextColCompile:
    Next c
    '
    CompileColumnFilters = cnt
End Function

Private Function GetCellFilterDisplay(ByRef rawVal As Variant, ByVal colIdx As Long) As String
    If IsEmpty(rawVal) Or IsNull(rawVal) Then Exit Function
    If IsError(rawVal) Then
        GetCellFilterDisplay = FormatErrorVariant(rawVal)
    ElseIf m_cols(colIdx).ColType = lbColCheckBox Then
        Dim bVal As Boolean
        If IsNumeric(rawVal) Or VarType(rawVal) = vbBoolean Then bVal = CBool(rawVal)
        GetCellFilterDisplay = IIf(bVal, "True", "False")
    ElseIf m_cols(colIdx).ColType = lbColColorBadge Then
        Dim dummyC As Long, dummyH As Boolean, bTxt As String
        ParseBadgeValue rawVal, False, 0, dummyC, bTxt, dummyH
        GetCellFilterDisplay = bTxt
    ElseIf LenB(m_cols(colIdx).NumberFormat) = 0 Then
        GetCellFilterDisplay = CStr(rawVal)
    Else
        GetCellFilterDisplay = FormatCellValue(rawVal, colIdx)
    End If
End Function

Private Function InSortedStringSet(ByRef keyLower As String _
                                 , ByRef sortedArr() As String _
                                 , ByVal itemCount As Long) As Boolean
    Dim lo As Long: lo = 0
    Dim hi As Long: hi = itemCount - 1
    Dim midIdx As Long, cmp As Long
    Do While lo <= hi
        midIdx = lo + (hi - lo) \ 2
        cmp = StrComp(sortedArr(midIdx), keyLower, vbBinaryCompare)
        If cmp = 0 Then
            InSortedStringSet = True
            Exit Function
        ElseIf cmp < 0 Then
            lo = midIdx + 1
        Else
            hi = midIdx - 1
        End If
    Loop
End Function

Private Function RowMatchesCompiledFilters(ByVal srcRow As Long _
                                         , ByRef flts() As CompiledColFilter _
                                         , ByVal fltCount As Long) As Boolean
    Dim i As Long, colIdx As Long, rawVal As Variant
    Dim dVal As Double, dtVal As Date, sDisp As String
    Dim dummyC As Long, dummyH As Boolean
    '
    For i = 0 To fltCount - 1
        colIdx = flts(i).Col
        rawVal = m_data(colIdx, srcRow)
        '
        Select Case flts(i).OpKind
            Case fltNumOp
                If IsEmpty(rawVal) Or IsNull(rawVal) Or IsError(rawVal) Then Exit Function
                If VarType(rawVal) = vbBoolean Or Not IsNumeric(rawVal) Then Exit Function
                dVal = CDbl(rawVal)
                Select Case flts(i).CmpOp
                    Case 1: If Not (dVal >= flts(i).RhsNum) Then Exit Function
                    Case 2: If Not (dVal <= flts(i).RhsNum) Then Exit Function
                    Case 3: If Not (dVal <> flts(i).RhsNum) Then Exit Function
                    Case 4: If Not (dVal > flts(i).RhsNum) Then Exit Function
                    Case 5: If Not (dVal < flts(i).RhsNum) Then Exit Function
                    Case 6: If Not (dVal = flts(i).RhsNum) Then Exit Function
                End Select
            '
            Case fltDateOp
                If Not IsDate(rawVal) Then Exit Function
                dtVal = CDate(rawVal)
                Select Case flts(i).CmpOp
                    Case 1: If Not (dtVal >= flts(i).RhsDate) Then Exit Function
                    Case 2: If Not (dtVal <= flts(i).RhsDate) Then Exit Function
                    Case 3: If Not (dtVal <> flts(i).RhsDate) Then Exit Function
                    Case 4: If Not (dtVal > flts(i).RhsDate) Then Exit Function
                    Case 5: If Not (dtVal < flts(i).RhsDate) Then Exit Function
                    Case 6: If Not (dtVal = flts(i).RhsDate) Then Exit Function
                End Select
            '
            Case fltCustomCond
                Dim m1 As Boolean
                m1 = EvalCompiledClause(srcRow, rawVal, colIdx, flts(i).Clause1)
                If flts(i).HasClause2 Then
                    If flts(i).JoinOr Then
                        If Not m1 Then
                            If Not EvalCompiledClause(srcRow, rawVal, colIdx, flts(i).Clause2) Then Exit Function
                        End If
                    Else
                        If Not m1 Then Exit Function
                        If Not EvalCompiledClause(srcRow, rawVal, colIdx, flts(i).Clause2) Then Exit Function
                    End If
                ElseIf Not m1 Then
                    Exit Function
                End If
            '
            Case fltValueSet
                If m_cols(colIdx).AllowedSetCount <= 0 Then Exit Function
                sDisp = LCase$(GetCachedCellDisplay(srcRow, colIdx))
                If Not InSortedStringSet(sDisp, m_cols(colIdx).AllowedValues, m_cols(colIdx).AllowedSetCount) Then
                    Exit Function
                End If
            '
            Case Else
                If IsEmpty(rawVal) Or IsNull(rawVal) Then
                    If Not (flts(i).OpKind = fltTextNe Or (flts(i).OpKind = fltTextEq And flts(i).CmpOp = 3)) Then
                        Exit Function
                    End If
                Else
                    sDisp = LCase$(GetCachedCellDisplay(srcRow, colIdx))
                    '
                    Select Case flts(i).OpKind
                        Case fltSubstrBinary
                            If InStr(1, sDisp, flts(i).RhsLower, vbBinaryCompare) = 0 Then Exit Function
                        Case fltWildcard
                            If Not (sDisp Like flts(i).RhsLower) Then Exit Function
                        Case fltTextEq
                            Dim tCmp As Long: tCmp = StrComp(sDisp, flts(i).RhsLower, vbBinaryCompare)
                            Select Case flts(i).CmpOp
                                Case 1: If Not (tCmp >= 0) Then Exit Function
                                Case 2: If Not (tCmp <= 0) Then Exit Function
                                Case 3: If Not (tCmp <> 0) Then Exit Function
                                Case 4: If Not (tCmp > 0) Then Exit Function
                                Case 5: If Not (tCmp < 0) Then Exit Function
                                Case Else: If tCmp <> 0 Then Exit Function
                            End Select
                        Case fltTextNe
                            If sDisp = flts(i).RhsLower Then Exit Function
                    End Select
                End If
        End Select
    Next i
    '
    RowMatchesCompiledFilters = True
End Function

Private Function EvalCompiledClause(ByVal srcRow As Long _
                                  , ByRef rawVal As Variant _
                                  , ByVal colIdx As Long _
                                  , ByRef cl As CompiledClause) As Boolean
    Select Case cl.DataKind
        Case cfkNumber
            If IsEmpty(rawVal) Or IsNull(rawVal) Or IsError(rawVal) Then Exit Function
            If VarType(rawVal) = vbBoolean Or Not IsNumeric(rawVal) Then Exit Function
            Dim nv As Double: nv = CDbl(rawVal)
            Select Case cl.Op
                Case copEquals:    EvalCompiledClause = (nv = cl.RhsNum)
                Case copNotEquals: EvalCompiledClause = (nv <> cl.RhsNum)
                Case copGreater:   EvalCompiledClause = (nv > cl.RhsNum)
                Case copGreaterEq: EvalCompiledClause = (nv >= cl.RhsNum)
                Case copLess:      EvalCompiledClause = (nv < cl.RhsNum)
                Case copLessEq:    EvalCompiledClause = (nv <= cl.RhsNum)
            End Select
        '
        Case cfkDate
            If IsEmpty(rawVal) Or IsNull(rawVal) Or Not IsDate(rawVal) Then Exit Function
            Dim dv As Date: dv = CDate(rawVal)
            Select Case cl.Op
                Case copEquals:    EvalCompiledClause = (dv = cl.RhsDate)
                Case copNotEquals: EvalCompiledClause = (dv <> cl.RhsDate)
                Case copGreater:   EvalCompiledClause = (dv > cl.RhsDate)
                Case copGreaterEq: EvalCompiledClause = (dv >= cl.RhsDate)
                Case copLess:      EvalCompiledClause = (dv < cl.RhsDate)
                Case copLessEq:    EvalCompiledClause = (dv <= cl.RhsDate)
            End Select
        '
        Case Else
            Dim sLow As String: sLow = LCase$(GetCachedCellDisplay(srcRow, colIdx))
            Select Case cl.Op
                Case copContains
                    If cl.LenRhs = 0 Then
                        EvalCompiledClause = True
                    Else
                        EvalCompiledClause = (InStr(1, sLow, cl.RhsLower, vbBinaryCompare) > 0)
                    End If
                Case copNotContains
                    If cl.LenRhs = 0 Then
                        EvalCompiledClause = True
                    Else
                        EvalCompiledClause = (InStr(1, sLow, cl.RhsLower, vbBinaryCompare) = 0)
                    End If
                Case copEquals
                    EvalCompiledClause = (StrComp(sLow, cl.RhsLower, vbBinaryCompare) = 0)
                Case copNotEquals
                    EvalCompiledClause = (StrComp(sLow, cl.RhsLower, vbBinaryCompare) <> 0)
                Case copGreater
                    If LenB(sLow) > 0 Then EvalCompiledClause = (StrComp(sLow, cl.RhsLower, vbBinaryCompare) > 0)
                Case copGreaterEq
                    If LenB(sLow) > 0 Then EvalCompiledClause = (StrComp(sLow, cl.RhsLower, vbBinaryCompare) >= 0)
                Case copLess
                    If LenB(sLow) > 0 Then EvalCompiledClause = (StrComp(sLow, cl.RhsLower, vbBinaryCompare) < 0)
                Case copLessEq
                    If LenB(sLow) > 0 Then EvalCompiledClause = (StrComp(sLow, cl.RhsLower, vbBinaryCompare) <= 0)
                Case copBeginsWith
                    If Len(sLow) < cl.LenRhs Then
                        EvalCompiledClause = False
                    Else
                        EvalCompiledClause = (StrComp(Left$(sLow, cl.LenRhs), cl.RhsLower, vbBinaryCompare) = 0)
                    End If
                Case copNotBeginsWith
                    If Len(sLow) < cl.LenRhs Then
                        EvalCompiledClause = True
                    Else
                        EvalCompiledClause = (StrComp(Left$(sLow, cl.LenRhs), cl.RhsLower, vbBinaryCompare) <> 0)
                    End If
                Case copEndsWith
                    If Len(sLow) < cl.LenRhs Then
                        EvalCompiledClause = False
                    Else
                        EvalCompiledClause = (StrComp(Right$(sLow, cl.LenRhs), cl.RhsLower, vbBinaryCompare) = 0)
                    End If
                Case copNotEndsWith
                    If Len(sLow) < cl.LenRhs Then
                        EvalCompiledClause = True
                    Else
                        EvalCompiledClause = (StrComp(Right$(sLow, cl.LenRhs), cl.RhsLower, vbBinaryCompare) <> 0)
                    End If
            End Select
    End Select
End Function

Private Sub RebuildProjection()
    If m_totalRows = 0 Then
        m_viewCount = 0
        Erase m_viewMap
        m_canNarrowPrev = False
        ClampSelectionAfterProjection
        InvalidatePoolBindings
        Exit Sub
    End If
    '
    Dim gLower As String: gLower = LCase$(Trim$(m_globalFilter))
    Dim hasGlobal As Boolean: hasGlobal = (LenB(gLower) > 0)
    Dim colFilters() As CompiledColFilter
    Dim colFltCount As Long: colFltCount = CompileColumnFilters(colFilters)
    '
    If hasGlobal Then EnsureSearchCacheCapacity
    '
    ' Fast incremental narrowing path: when extending previous global search with identical column filters,
    ' scan only the already-matched rows AND preserve existing sort order without re-sorting!
    If m_canNarrowPrev And hasGlobal And m_colFilterRev = m_prevColFilterRev And LenB(m_prevGlobalLower) > 0 Then
        If LenB(gLower) > LenB(m_prevGlobalLower) Then
            If InStr(1, gLower, m_prevGlobalLower, vbBinaryCompare) > 0 Then
                Dim vIdx As Long, narrowOut As Long, candSrc As Long
                For vIdx = 0 To m_viewCount - 1
                    candSrc = m_viewMap(vIdx)
                    If InStr(1, GetRowSearchBlob(candSrc), gLower, vbBinaryCompare) > 0 Then
                        m_viewMap(narrowOut) = candSrc
                        narrowOut = narrowOut + 1
                    End If
                Next vIdx
                m_viewCount = narrowOut
                m_prevGlobalLower = gLower
                ClampSelectionAfterProjection
                InvalidatePoolBindings
                Exit Sub
            End If
        End If
    End If
    '
    ReDim m_viewMap(0 To m_totalRows - 1)
    Dim r As Long, outCnt As Long
    '
    If Not hasGlobal And colFltCount = 0 Then
        For r = 0 To m_totalRows - 1
            m_viewMap(r) = r
        Next r
        outCnt = m_totalRows
    ElseIf hasGlobal And colFltCount = 0 Then
        For r = 0 To m_totalRows - 1
            If InStr(1, GetRowSearchBlob(r), gLower, vbBinaryCompare) > 0 Then
                m_viewMap(outCnt) = r
                outCnt = outCnt + 1
            End If
        Next r
    ElseIf Not hasGlobal And colFltCount > 0 Then
        For r = 0 To m_totalRows - 1
            If RowMatchesCompiledFilters(r, colFilters, colFltCount) Then
                m_viewMap(outCnt) = r
                outCnt = outCnt + 1
            End If
        Next r
    Else
        For r = 0 To m_totalRows - 1
            If RowMatchesCompiledFilters(r, colFilters, colFltCount) Then
                If InStr(1, GetRowSearchBlob(r), gLower, vbBinaryCompare) > 0 Then
                    m_viewMap(outCnt) = r
                    outCnt = outCnt + 1
                End If
            End If
        Next r
    End If
    '
    m_viewCount = outCnt
    If m_viewCount > 1 And m_sortCount > 0 Then
        PreparePrimarySortKeys
        Dim aux() As Long
        ReDim aux(0 To m_viewCount - 1)
        MergeSortView 0, m_viewCount - 1, aux
        Erase m_sortPrimaryKind
        Erase m_sortPrimaryNum
        Erase m_sortPrimaryStr
    End If
    '
    m_prevGlobalLower = gLower
    m_prevColFilterRev = m_colFilterRev
    m_canNarrowPrev = True
    '
    ClampSelectionAfterProjection
    InvalidatePoolBindings
End Sub

Private Sub ClampSelectionAfterProjection()
    If m_hoverViewRow >= m_viewCount Then m_hoverViewRow = -1
    If m_hoverGutterRow >= m_viewCount Then m_hoverGutterRow = -1
    If m_viewCount <= 0 Then
        m_activeViewRow = -1
        m_anchorViewRow = -1
        ClearCellSelectionState
        Exit Sub
    End If
    If m_activeViewRow >= m_viewCount Then m_activeViewRow = m_viewCount - 1
    If m_anchorViewRow >= m_viewCount Then m_anchorViewRow = m_viewCount - 1
    If m_hasCellSelection Then
        If m_selRow2 >= m_viewCount Or m_selRow1 >= m_viewCount Or m_focusViewRow >= m_viewCount Then
            If m_activeViewRow >= 0 Then
                SetSingleCellRect m_activeViewRow, ClampLng(m_activeCol, 0, m_colCount - 1)
            Else
                ClearCellSelectionState
            End If
        End If
    End If
End Sub

Private Function HasAnyFilter() As Boolean
    If LenB(Trim$(m_globalFilter)) > 0 Then
        HasAnyFilter = True
    Else
        HasAnyFilter = HasColumnFilters()
    End If
End Function

Private Function HasColumnFilters() As Boolean
    Dim c As Long
    For c = 0 To m_colCount - 1
        If IsColumnFiltered(c) Then
            HasColumnFilters = True
            Exit Function
        End If
    Next c
End Function

Private Sub ClassifyVariantSortKey(ByRef rawV As Variant _
                                 , ByVal isBadge As Boolean _
                                 , ByRef outKind As Byte _
                                 , ByRef outNum As Double _
                                 , ByRef outStrLower As String)
    ' Strict transitive total order:
    '   Kind 0 = Numeric / Date (including numeric strings without D/E scientific notation)
    '   Kind 1 = Non-empty Text / Error
    '   Kind 2 = Boolean (False -> 0#, True -> 1#)
    '   Kind 3 = Blank (Empty, Null, "") -> always last regardless of Asc/Desc
    If IsEmpty(rawV) Or IsNull(rawV) Then
        outKind = 3
        Exit Sub
    End If
    Dim sVal As String
    If isBadge Then
        Dim dummyC As Long, dummyH As Boolean
        ParseBadgeValue rawV, False, 0, dummyC, sVal, dummyH
        If LenB(sVal) = 0 Then
            outKind = 3
        ElseIf IsNumeric(sVal) And Not (sVal Like "*[DdEe]*") Then
            outKind = 0
            outNum = CDbl(sVal)
        Else
            outKind = 1
            outStrLower = LCase$(sVal)
        End If
        Exit Sub
    End If
    '
    Dim vt As VbVarType: vt = VarType(rawV)
    Select Case vt
        Case vbBoolean
            outKind = 2
            outNum = IIf(CBool(rawV), 1#, 0#)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte, vbDate, 20
            outKind = 0
            outNum = CDbl(rawV)
        Case vbError
            outKind = 1
            outStrLower = LCase$(FormatErrorVariant(rawV))
        Case Else
            sVal = CStr(rawV)
            If LenB(sVal) = 0 Then
                outKind = 3
            ElseIf IsNumeric(sVal) And Not (sVal Like "*[DdEe]*") Then
                outKind = 0
                outNum = CDbl(sVal)
            Else
                outKind = 1
                outStrLower = LCase$(sVal)
            End If
    End Select
End Sub

' Pre-extracts typed/lowercased keys for the primary sort column in O(N) so the O(N log N)
' MergeSort uses direct Double comparisons & binary StrComp (4x-6x faster on 25k+ rows!)
Private Sub PreparePrimarySortKeys()
    Dim col0 As Long: col0 = m_sortRules(0).Col
    m_sortPrimaryDir = m_sortRules(0).Direction
    m_sortPrimaryHasStr = False
    '
    ReDim m_sortPrimaryKind(0 To m_totalRows - 1)
    ReDim m_sortPrimaryNum(0 To m_totalRows - 1)
    Erase m_sortPrimaryStr
    '
    If col0 < 0 Or col0 >= m_colCount Then Exit Sub
    '
    Dim isBadge As Boolean: isBadge = (m_cols(col0).ColType = lbColColorBadge)
    Dim v As Long, src As Long, kKind As Byte, kNum As Double, kStr As String
    '
    For v = 0 To m_viewCount - 1
        src = m_viewMap(v)
        ClassifyVariantSortKey m_data(col0, src), isBadge, kKind, kNum, kStr
        m_sortPrimaryKind(src) = kKind
        If kKind = 0 Or kKind = 2 Then
            m_sortPrimaryNum(src) = kNum
        ElseIf kKind = 1 Then
            If Not m_sortPrimaryHasStr Then
                ReDim m_sortPrimaryStr(0 To m_totalRows - 1)
                m_sortPrimaryHasStr = True
            End If
            m_sortPrimaryStr(src) = kStr
        End If
    Next v
End Sub

Private Sub MergeSortView(ByVal lowIdx As Long, ByVal highIdx As Long, ByRef aux() As Long)
    If lowIdx >= highIdx Then Exit Sub
    Dim midIdx As Long: midIdx = lowIdx + (highIdx - lowIdx) \ 2
    MergeSortView lowIdx, midIdx, aux
    MergeSortView midIdx + 1, highIdx, aux
    '
    ' Early exit if left and right runs are already ordered!
    If CompareSourceRows(m_viewMap(midIdx), m_viewMap(midIdx + 1)) <= 0 Then Exit Sub
    '
    Dim k As Long
    For k = lowIdx To highIdx
        aux(k) = m_viewMap(k)
    Next k
    '
    Dim i As Long: i = lowIdx
    Dim j As Long: j = midIdx + 1
    k = lowIdx
    '
    Do While i <= midIdx And j <= highIdx
        If CompareSourceRows(aux(i), aux(j)) <= 0 Then
            m_viewMap(k) = aux(i)
            i = i + 1
        Else
            m_viewMap(k) = aux(j)
            j = j + 1
        End If
        k = k + 1
    Loop
    '
    Do While i <= midIdx
        m_viewMap(k) = aux(i)
        i = i + 1
        k = k + 1
    Loop
    Do While j <= highIdx
        m_viewMap(k) = aux(j)
        j = j + 1
        k = k + 1
    Loop
End Sub

Private Function CompareSourceRows(ByVal srcA As Long, ByVal srcB As Long) As Long
    ' Fast O(1) comparison on pre-extracted primary sort column (keeps Blanks=3 at bottom in both Asc & Desc!)
    Dim kA As Byte: kA = m_sortPrimaryKind(srcA)
    Dim kB As Byte: kB = m_sortPrimaryKind(srcB)
    Dim cmp As Long
    '
    If kA = 3 Or kB = 3 Then
        If kA <> kB Then
            CompareSourceRows = IIf(kA = 3, 1, -1)
            Exit Function
        End If
    ElseIf kA <> kB Then
        CompareSourceRows = IIf(kA < kB, -1, 1) * m_sortPrimaryDir
        Exit Function
    ElseIf kA = 0 Or kA = 2 Then
        Dim dA As Double: dA = m_sortPrimaryNum(srcA)
        Dim dB As Double: dB = m_sortPrimaryNum(srcB)
        If dA < dB Then
            CompareSourceRows = -m_sortPrimaryDir
            Exit Function
        ElseIf dA > dB Then
            CompareSourceRows = m_sortPrimaryDir
            Exit Function
        End If
    Else
        cmp = StrComp(m_sortPrimaryStr(srcA), m_sortPrimaryStr(srcB), vbBinaryCompare)
        If cmp <> 0 Then
            CompareSourceRows = cmp * m_sortPrimaryDir
            Exit Function
        End If
    End If
    '
    ' Tie-breaker across secondary sort rules (if any)
    If m_sortCount > 1 Then
        Dim s As Long, colIdx As Long
        For s = 1 To m_sortCount - 1
            colIdx = m_sortRules(s).Col
            If colIdx >= 0 And colIdx < m_colCount Then
                cmp = CompareColumnCells(colIdx, srcA, srcB, m_sortRules(s).Direction)
                If cmp <> 0 Then
                    CompareSourceRows = cmp
                    Exit Function
                End If
            End If
        Next s
    End If
    CompareSourceRows = 0
End Function

Private Function CompareColumnCells(ByVal colIdx As Long, ByVal srcA As Long, ByVal srcB As Long, ByVal dirSign As Long) As Long
    Dim isBadge As Boolean: isBadge = (m_cols(colIdx).ColType = lbColColorBadge)
    Dim kA As Byte, nA As Double, sA As String
    Dim kB As Byte, nB As Double, sB As String
    ClassifyVariantSortKey m_data(colIdx, srcA), isBadge, kA, nA, sA
    ClassifyVariantSortKey m_data(colIdx, srcB), isBadge, kB, nB, sB
    '
    If kA = 3 And kB = 3 Then Exit Function
    If kA = 3 Then CompareColumnCells = 1: Exit Function   ' Keep blanks at bottom regardless of Asc/Desc
    If kB = 3 Then CompareColumnCells = -1: Exit Function
    If kA <> kB Then
        CompareColumnCells = IIf(kA < kB, -1, 1) * dirSign
        Exit Function
    End If
    If kA = 0 Or kA = 2 Then
        If nA < nB Then
            CompareColumnCells = -dirSign
        ElseIf nA > nB Then
            CompareColumnCells = dirSign
        End If
    Else
        CompareColumnCells = StrComp(sA, sB, vbBinaryCompare) * dirSign
    End If
End Function

Private Function CompareVariants(ByRef a As Variant, ByRef b As Variant) As Long
    Dim kA As Byte, nA As Double, sA As String
    Dim kB As Byte, nB As Double, sB As String
    ClassifyVariantSortKey a, False, kA, nA, sA
    ClassifyVariantSortKey b, False, kB, nB, sB
    If kA = kB Then
        If kA = 3 Then Exit Function
        If kA = 0 Or kA = 2 Then
            If nA < nB Then CompareVariants = -1 Else If nA > nB Then CompareVariants = 1
        Else
            CompareVariants = StrComp(sA, sB, vbBinaryCompare)
        End If
    Else
        CompareVariants = IIf(kA < kB, -1, 1)
    End If
End Function

'===============================================================================
' Chrome Construction & 4-Quadrant Freeze-Pane Layout Engine
'===============================================================================
Private Sub BuildChrome()
    DestroyInputBox
    m_inputState.Active = False
    Dim rmIdx As Long
    For rmIdx = m_hostFrame.Controls.Count - 1 To 0 Step -1
        m_hostFrame.Controls.Remove rmIdx
    Next rmIdx
    Erase m_pool
    m_poolCount = 0
    Erase m_toolPillBg
    Erase m_toolPillTxt
    Erase m_headerLabels
    Erase m_headerSortLabels
    Erase m_frzHeaderDividers
    m_frzHeaderDivCap = 0
    m_frzHeaderDivCount = 0
    Erase m_headerDividers
    m_headerDivCap = 0
    m_headerDivCount = 0
    Erase m_filterDropBtnBg
    Erase m_filterDropBtns
    Erase m_frzVertGridLines
    m_frzVertGridCap = 0
    m_frzVertGridCount = 0
    Erase m_vertGridLines
    m_vertGridCap = 0
    m_vertGridCount = 0
    Erase m_colPaneIsFrozen
    m_headerColCap = 0
    m_fltDropBuilt = False
    m_fltDropCondBuilt = False
    m_fltDropOpen = False
    m_fltOpMenuTarget = 0
    Erase m_fltDropPool
    Erase m_fltTabBg
    Erase m_fltTabTxt
    Erase m_fltDropBtnBg
    Erase m_fltDropBtnTxt
    Erase m_fltOpItemTxt
    Set m_fltOpMenuOverlay = Nothing
    Set m_fltOpMenuFrame = Nothing
    Set m_fltVal2Box = Nothing
    Set m_fltVal1Box = Nothing
    Set m_fltDropCondOverlay = Nothing
    Set m_fltDropCondFrame = Nothing
    Set m_fltDropBotOverlay = Nothing
    Set m_fltDropBotFrame = Nothing
    Set m_fltDropListOverlay = Nothing
    Set m_fltDropListFrame = Nothing
    Set m_fltDropTopOverlay = Nothing
    Set m_fltDropTopFrame = Nothing
    Set m_fltDropSearch = Nothing
    Set m_fltDropAllBox = Nothing
    Set m_fltDropHoverBand = Nothing
    Set m_fltOpHoverBand = Nothing
    m_summaryBuilt = False
    m_hasSummaryPane = False
    m_summaryColCap = 0
    m_frzSummaryDivCap = 0
    m_frzSummaryDivCount = 0
    m_summaryDivCap = 0
    m_summaryDivCount = 0
    m_summaryZOrderDirty = True
    Erase m_summaryLabels
    Erase m_summaryColPaneIsFrozen
    Erase m_frzSummaryDividers
    Erase m_summaryDividers
    Set m_summaryLine = Nothing
    Set m_summaryBg = Nothing
    Set m_summaryCornerBg = Nothing
    Set m_summaryCornerRightDiv = Nothing
    Set m_frozenSummaryFrame = Nothing
    Set m_summaryFrame = Nothing
    Set m_frozenSummaryOverlay = Nothing
    Set m_summaryOverlay = Nothing
    m_ctxMenuBuilt = False
    m_ctxMenuOpen = False
    m_ctxHoverIdx = -1
    m_ctxZOrderDirty = True
    Erase m_ctxSepLines
    Erase m_ctxItemLbls
    Erase m_ctxShortLbls
    Set m_ctxHoverBand = Nothing
    Set m_ctxMenuOverlay = Nothing
    Set m_ctxMenuFrame = Nothing
    m_clrPickBuilt = False
    m_clrPickOpen = False
    m_clrHoverIdx = -1
    m_clrHoverApply = False
    Erase m_clrSwatches
    Set m_clrHoverBox = Nothing
    Set m_clrPreviewBox = Nothing
    Set m_clrHexBox = Nothing
    Set m_clrApplyBg = Nothing
    Set m_clrApplyTxt = Nothing
    Set m_clrPickOverlay = Nothing
    Set m_clrPickFrame = Nothing
    m_hoverToolIdx = -1
    m_hoverFilterBtnCol = -1
    m_hoverViewRow = -1
    m_hoverGutterRow = -1
    m_hoverCorner = False
    m_headerZOrderDirty = True
    m_bodyZOrderDirty = True
    m_layoutSyncedBounds = False
    Set m_measureLabel = Nothing
    '
    With m_hostFrame
        .Caption = vbNullString
        .ScrollBars = fmScrollBarsNone
        .BackColor = m_backColor
        .Enabled = m_enabled
    End With
    '
    ' Focusable TextBox inside client bounds (hidden visually behind child Frame HWNDs)
    Set m_focusSink = m_hostFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "FocusSink", True)
    With m_focusSink
        .Left = 1!
        .Top = 1!
        .Width = 2!
        .Height = 2!
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .TabStop = True
        .TabIndex = 0
    End With
    '
    ' Built-in Command & Search Toolbar Band
    Set m_toolbarBg = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ToolbarBg", False)
    InitSolidLine m_toolbarBg, m_footerBackColor
    '
    ' Dedicated Search Frame (direct child of m_hostFrame so its 4-sided border highlights cleanly on focus)
    Set m_searchFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "SearchFrm", False)
    With m_searchFrame
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = m_gridLineColor
        .SpecialEffect = fmSpecialEffectFlat
        .ScrollBars = fmScrollBarsNone
        .BackColor = RGB(255, 255, 255)
        .TabStop = True
        .TabIndex = 1
    End With
    '
    Set m_searchIcon = m_searchFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SearchLbl", True)
    With m_searchIcon
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_footerForeColor
        .Caption = "Search:"
        .WordWrap = False
        SyncToolbarFont m_searchIcon
    End With
    '
    Set m_searchBox = m_searchFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "SearchBox", True)
    With m_searchBox
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .SelectionMargin = False
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .ForeColor = m_foreColor
        .TabStop = True
        .TabIndex = 0
        SyncTextBoxFont m_searchBox
    End With
    '
    Set m_searchClearLbl = m_searchFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SearchClr", False)
    With m_searchClearLbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_footerForeColor
        .TextAlign = fmTextAlignCenter
        #If Mac Then
            .Caption = "x"
        #Else
            .Caption = ChrW$(UNICODE_MULTIPLY_X)
        #End If
        SyncClearIconFont m_searchClearLbl
    End With
    '
    Set m_searchIconHit = CreateHitOverlay(m_searchFrame, m_ctlPrefix & "SearchIconHit")
    Set m_searchClearHit = CreateHitOverlay(m_searchFrame, m_ctlPrefix & "SearchClrHit")
    m_searchClearHit.Visible = False
    '
    Set m_toolbarFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "Toolbar", False)
    InitBorderlessFrame m_toolbarFrame, m_footerBackColor
    m_toolbarFrame.TabStop = False
    '
    Set m_toolbarOverlay = CreateHitOverlay(m_toolbarFrame, m_ctlPrefix & "ToolbarHit")
    Set m_toolbarLine = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ToolbarLine", False)
    InitSolidLine m_toolbarLine, m_gridLineColor
    '
    ' Header background strip (covers top-right scrollbar corner cleanly)
    Set m_headerBg = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HeaderBg", True)
    With m_headerBg
        .BackStyle = fmBackStyleOpaque
        .BackColor = m_headerBackColor
        .BorderStyle = fmBorderStyleNone
        .Caption = vbNullString
    End With
    '
    ' Top-left Frozen Header Frame
    Set m_frozenHeaderFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "FrozenHdr", False)
    InitBorderlessFrame m_frozenHeaderFrame, m_headerBackColor
    '
    ' Top-left Select-All Corner Box (inside m_frozenHeaderFrame)
    Set m_cornerBg = m_frozenHeaderFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CornerBg", False)
    InitSolidLine m_cornerBg, m_headerBackColor
    Set m_cornerGlyph = m_frozenHeaderFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CornerGl", False)
    With m_cornerGlyph
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = RGB(148, 163, 184)
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        #If Mac Then
            .Caption = "+"
        #Else
            .Caption = ChrW$(UNICODE_CORNER_ALL)
        #End If
        SyncToolbarFont m_cornerGlyph
    End With
    Set m_cornerRightDiv = m_frozenHeaderFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CornerDiv", False)
    InitSolidLine m_cornerRightDiv, m_gridLineColor
    '
    ' Top-right Scrollable Header Frame (ScrollLeft synced with m_bodyFrame)
    Set m_headerFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "ScrollHdr", True)
    InitBorderlessFrame m_headerFrame, m_headerBackColor
    '
    ' 1px horizontal divider below header/filter band
    Set m_headerLine = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HdrLine", True)
    InitSolidLine m_headerLine, m_gridLineColor
    '
    ' Bottom-left Frozen Body Frame (ScrollTop synced with m_bodyFrame)
    Set m_frozenBodyFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "FrozenBody", False)
    InitBorderlessFrame m_frozenBodyFrame, m_backColor
    SyncFrameDefaultFont m_frozenBodyFrame
    Set m_gutterBaseBg = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "GutBase", False)
    InitSolidLine m_gutterBaseBg, m_headerBackColor
    Set m_gutterHoverBox = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "GutHov", False)
    InitSolidLine m_gutterHoverBox, RGB(226, 232, 240)
    Set m_gutterSpanBox = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "GutSpan", False)
    InitSolidLine m_gutterSpanBox, m_headerBackColor
    Set m_frozenHoverBand = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FrzHov", False)
    InitSolidLine m_frozenHoverBand, m_hoverColor
    Set m_frozenSelRangeBox = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FrzSelRng", False)
    InitSolidLine m_frozenSelRangeBox, m_backColor
    Set m_frozenActCellBg = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FrzActBg", False)
    InitSolidLine m_frozenActCellBg, m_backColor
    Set m_frozenBottomGridLine = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FrzBotLn", False)
    InitSolidLine m_frozenBottomGridLine, m_gridLineColor
    Set m_gutterRightLine = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "GutLine", False)
    InitSolidLine m_gutterRightLine, m_gridLineColor
    '
    ' Bottom-left horizontal scrollbar filler strip
    Set m_frozenBottomFiller = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FrozenFill", False)
    InitSolidLine m_frozenBottomFiller, m_headerBackColor
    '
    ' Main Scrollable Body Frame (owns native MSForms ScrollBars)
    Set m_bodyFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "ScrollBody", True)
    InitBorderlessFrame m_bodyFrame, m_backColor
    SyncFrameDefaultFont m_bodyFrame
    Set m_hoverBand = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HovBand", False)
    InitSolidLine m_hoverBand, m_hoverColor
    Set m_selRangeBox = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SelRng", False)
    InitSolidLine m_selRangeBox, m_backColor
    Set m_actCellBg = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ActBg", False)
    InitSolidLine m_actCellBg, m_backColor
    Set m_bottomGridLine = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "BotLn", False)
    InitSolidLine m_bottomGridLine, m_gridLineColor
    Set m_rightMaskStrip = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "RMask", False)
    InitSolidLine m_rightMaskStrip, m_backColor
    '
    ' Vertical freeze-pane splitter line
    Set m_freezeLine = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FreezeLine", False)
    InitSolidLine m_freezeLine, m_freezeLineColor
    '
    ' Footer strip & status text (left & right status labels)
    Set m_footerLine = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FooterLine", False)
    InitSolidLine m_footerLine, m_gridLineColor
    Set m_footerBg = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FooterBg", False)
    InitSolidLine m_footerBg, m_footerBackColor
    Set m_footerLabel = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FooterLbl", False)
    With m_footerLabel
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_footerForeColor
        .WordWrap = False
        SyncToolbarFont m_footerLabel
    End With
    Set m_footerRightLabel = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FooterRightLbl", False)
    With m_footerRightLabel
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_footerForeColor
        .TextAlign = fmTextAlignRight
        .WordWrap = False
        SyncToolbarFont m_footerRightLabel
    End With
    '
    ' Empty-state message inside m_bodyFrame
    Set m_emptyLabel = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "EmptyLbl", False)
    With m_emptyLabel
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_footerForeColor
        .TextAlign = fmTextAlignCenter
        .Caption = m_emptyText
        .WordWrap = False
        SyncLabelFont m_emptyLabel
    End With
    '
    ' Active-row & active-cell hollow 1px focus outlines (one per body pane)
    Set m_frozenActRowBox = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FrzActRow", False)
    InitHollowBox m_frozenActRowBox, m_selectionColor
    Set m_actRowBox = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ActRow", False)
    InitHollowBox m_actRowBox, m_selectionColor
    Set m_frozenActiveCellBox = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FrzActCell", False)
    InitHollowBox m_frozenActiveCellBox, m_selectionColor
    Set m_activeCellBox = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ActCell", False)
    InitHollowBox m_activeCellBox, m_selectionColor
    ResetOverlayRectCaches
    m_cornerLastBg = -1
    m_cornerLastFg = -1
    '
    ' Transparent hit-test overlays (1 per quadrant -> 0 control-array wrapper classes!)
    Set m_frozenHeaderOverlay = CreateHitOverlay(m_frozenHeaderFrame, m_ctlPrefix & "FrzHdrHit")
    Set m_headerOverlay = CreateHitOverlay(m_headerFrame, m_ctlPrefix & "HdrHit")
    Set m_frozenBodyOverlay = CreateHitOverlay(m_frozenBodyFrame, m_ctlPrefix & "FrzBodyHit")
    Set m_bodyOverlay = CreateHitOverlay(m_bodyFrame, m_ctlPrefix & "BodyHit")
    '
    BuildFilterDropdownShells
    EnsureMeasureLabel
End Sub

Private Sub InitHollowBox(ByVal lbl As MSForms.Label, ByVal borderCol As Long)
    With lbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = borderCol
        .SpecialEffect = fmSpecialEffectFlat
        .Caption = vbNullString
    End With
End Sub

Private Sub InitBorderlessFrame(ByVal frm As MSForms.Frame, ByVal bgColor As Long)
    With frm
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .ScrollBars = fmScrollBarsNone
        .BackColor = bgColor
    End With
End Sub

Private Sub InitSolidLine(ByVal lbl As MSForms.Label, ByVal colorVal As Long)
    With lbl
        .BackStyle = fmBackStyleOpaque
        .BackColor = colorVal
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .Caption = vbNullString
    End With
End Sub

Private Function CreateHitOverlay(ByVal containerFrame As MSForms.Frame, ByVal ctlName As String) As MSForms.Image
    Dim img As MSForms.Image
    Set img = containerFrame.Controls.Add(PROG_IMAGE, ctlName, True)
    With img
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .Left = 0!
        .Top = 0!
    End With
    Set CreateHitOverlay = img
End Function

Private Function GutterWidthPt() As Single
    GutterWidthPt = IIf(m_showRowSelector, SnapX(ROW_GUTTER_W_PT), 0!)
End Function

Private Function HasFrozenDataColumns() As Boolean
    HasFrozenDataColumns = (m_frozenWidthPt > GutterWidthPt() + 0.1!)
End Function

Private Sub ComputeColumnGeometry(ByVal maxFrozenWidth As Single)
    Dim c As Long, visSeen As Long
    Dim gutterW As Single: gutterW = GutterWidthPt()
    Dim frzLeft As Single: frzLeft = gutterW
    Dim scrLeft As Single
    '
    m_gutterWidthPt = gutterW
    m_cellTextOffsetY = MaxSng(0!, SnapY((m_rowHeight - m_measuredTextHeight) / 2!))
    m_horzLineOffsetY = SnapY(m_rowHeight - m_pxToPtY)
    m_hBoxHeightPt = SnapY(m_rowHeight + m_pxToPtY)
    m_cellLabelHeightPt = CSng(MaxLng(2, Int((m_measuredTextHeight + m_linePtY + 17.99!) / 18!))) * 18!
    m_badgeBoxSzPt = SnapX(MaxSng(7.5!, m_measuredTextHeight - 2.25!))
    m_badgeBoxOffsetY = SnapY((m_rowHeight - m_badgeBoxSzPt) / 2!)
    Dim badgeTxtOffLeft As Single: badgeTxtOffLeft = SnapX(m_padLeft + m_badgeBoxSzPt + 4.5!)
    Dim chkSz As Single: chkSz = SnapX(ClampSng(m_measuredTextHeight - 1.5!, 9!, 14.25!))
    m_chkOffsetY = SnapY((m_rowHeight - chkSz) / 2!)
    m_chkFontSzPt = MaxSng(7.5!, m_fontSize - 1.5!)
    #If Mac Then
        m_chkGlyphStr = "x"
    #Else
        m_chkGlyphStr = ChrW$(UNICODE_HEAVY_CHECK)
    #End If
    m_barHPt = MaxSng(6!, m_rowHeight - 4.5!)
    m_barOffsetY = SnapY((m_rowHeight - m_barHPt) / 2!)
    m_swatchHPt = MaxSng(6!, m_rowHeight - SWATCH_INSET_PT * 2!)
    m_swatchOffsetY = SnapY((m_rowHeight - m_swatchHPt) / 2!)
    '
    Dim maxFrzCols As Long: maxFrzCols = MinLng(m_frozenColumns, MaxLng(0, TotalVisibleColumns() - 1))
    Dim freezeStopped As Boolean
    For c = 0 To m_colCount - 1
        If Not m_cols(c).Visible Or m_cols(c).Width <= 0! Then
            m_cols(c).IsFrozen = False
            m_cols(c).Left = 0!
        Else
            visSeen = visSeen + 1
            If Not freezeStopped And visSeen <= maxFrzCols And (frzLeft + m_cols(c).Width <= maxFrozenWidth Or frzLeft <= gutterW + 0.05!) Then
                m_cols(c).IsFrozen = True
                m_cols(c).Left = frzLeft
                frzLeft = SnapX(frzLeft + m_cols(c).Width)
            Else
                freezeStopped = True
                m_cols(c).IsFrozen = False
                m_cols(c).Left = scrLeft
                scrLeft = SnapX(scrLeft + m_cols(c).Width)
            End If
            '
            Dim cL As Single: cL = m_cols(c).Left
            Dim cW As Single: cW = m_cols(c).Width
            With m_cols(c)
                .TextLeftPt = SnapX(cL + m_padLeft)
                .TextWidthPt = MaxSng(4!, cW - m_padLeft - m_padRight)
                .SwatchWPt = MaxSng(8!, cW - m_padLeft - m_padRight)
                .SwatchLeftPt = SnapX(cL + (cW - .SwatchWPt) / 2!)
                .BadgeSwatchLeftPt = .TextLeftPt
                .BadgeTextLeftPt = SnapX(cL + badgeTxtOffLeft)
                .BadgeTextWidthPt = MaxSng(4!, cW - badgeTxtOffLeft - m_padRight)
                .ChkSzPt = chkSz
                .ChkLeftPt = SnapX(cL + (cW - chkSz) / 2!)
                #If Mac Then
                    .ChkTxtLeftPt = SnapX(.ChkLeftPt - 3!)
                #Else
                    .ChkTxtLeftPt = SnapX(.ChkLeftPt - 3! + m_pxToPtX)
                #End If
                .BarLeftPt = SnapX(cL + 2.25!)
                .BarMaxWPt = MaxSng(4!, cW - 4.5!)
            End With
        End If
    Next c
    '
    m_frozenWidthPt = frzLeft
    m_scrollColsWidthPt = scrLeft
    m_hasFrozenDataCols = (m_frozenWidthPt > gutterW + 0.1!)
End Sub

Private Function HasVisibleFlexColumns() As Boolean
    Dim c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).FlexWeight > 0! Then
            HasVisibleFlexColumns = True
            Exit Function
        End If
    Next c
End Function

Private Function ResolveFlexColumnWidths(ByVal totalDataAvailW As Single) As Boolean
    Dim c As Long, flexCnt As Long, lastFlexCol As Long: lastFlexCol = -1
    Dim totalWeight As Double, fixedSumW As Single
    '
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible Then
            If m_cols(c).FlexWeight > 0! Then
                totalWeight = totalWeight + CDbl(m_cols(c).FlexWeight)
                lastFlexCol = c
                flexCnt = flexCnt + 1
            ElseIf m_cols(c).Width > 0! Then
                fixedSumW = SnapX(fixedSumW + m_cols(c).Width)
            End If
        End If
    Next c
    If flexCnt <= 0 Or totalWeight <= 0# Then Exit Function
    '
    Dim remW As Single: remW = SnapX(totalDataAvailW - fixedSumW)
    Dim minFlexSum As Single: minFlexSum = SnapX(CSng(flexCnt) * MIN_COL_WIDTH_PT)
    Dim changed As Boolean
    '
    If remW <= minFlexSum Then
        For c = 0 To m_colCount - 1
            If m_cols(c).Visible And m_cols(c).FlexWeight > 0! Then
                If Abs(m_cols(c).Width - MIN_COL_WIDTH_PT) >= 0.05! Then
                    m_cols(c).Width = MIN_COL_WIDTH_PT
                    changed = True
                End If
            End If
        Next c
        ResolveFlexColumnWidths = changed
        Exit Function
    End If
    '
    Dim allocW As Single, flexRem As Long: flexRem = flexCnt
    Dim newW As Single, reserveAfter As Single
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).FlexWeight > 0! Then
            flexRem = flexRem - 1
            If c = lastFlexCol Then
                newW = SnapX(MaxSng(MIN_COL_WIDTH_PT, remW - allocW))
            Else
                newW = SnapX(MaxSng(MIN_COL_WIDTH_PT, CSng(CDbl(remW) * CDbl(m_cols(c).FlexWeight) / totalWeight)))
                reserveAfter = SnapX(CSng(flexRem) * MIN_COL_WIDTH_PT)
                If allocW + newW + reserveAfter > remW Then
                    newW = SnapX(MaxSng(MIN_COL_WIDTH_PT, remW - allocW - reserveAfter))
                End If
                allocW = SnapX(allocW + newW)
            End If
            If Abs(m_cols(c).Width - newW) >= 0.05! Then
                m_cols(c).Width = newW
                changed = True
            End If
        End If
    Next c
    ResolveFlexColumnWidths = changed
End Function

Private Sub UpdateLayout()
    If Not m_isInitialized Then Exit Sub
    '
    Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
    Dim hostInH As Single: hostInH = m_hostFrame.InsideHeight
    If hostInW <= 8! Or hostInH <= 8! Then Exit Sub
    '
    If HasVisibleFlexColumns() Then
        Dim estSplit As Single: estSplit = IIf(m_frozenColumns > 0 And m_colCount > 1, SnapX(1.5!), 0!)
        ResolveFlexColumnWidths MaxSng(18!, hostInW - GutterWidthPt() - estSplit)
    End If
    '
    ComputeColumnGeometry MaxSng(24!, hostInW - 54!)
    '
    Dim hasLeftPane As Boolean: hasLeftPane = (m_frozenWidthPt > 0!)
    Dim hasFrozenCols As Boolean: hasFrozenCols = HasFrozenDataColumns()
    Dim freezeSplitW As Single: freezeSplitW = IIf(hasFrozenCols, SnapX(1.5!), 0!)
    Dim frozenPaneW As Single: frozenPaneW = m_frozenWidthPt
    If hasLeftPane And frozenPaneW > hostInW - 42! Then frozenPaneW = SnapX(MaxSng(0!, hostInW - 42!))
    '
    Dim rightLeft As Single: rightLeft = SnapX(frozenPaneW + freezeSplitW)
    Dim rightW As Single: rightW = SnapX(MaxSng(18!, hostInW - rightLeft))
    '
    Dim showTools As Boolean: showTools = (m_showToolbar And m_toolbarItems <> lbToolNone)
    Dim toolBandH As Single: toolBandH = IIf(showTools, m_toolbarHeight, 0!)
    Dim toolDivH As Single: toolDivH = IIf(showTools, m_linePtY, 0!)
    Dim hdrTop As Single: hdrTop = SnapY(toolBandH + toolDivH)
    '
    Dim hdrBandH As Single: hdrBandH = SnapY(IIf(m_showHeaders, m_headerHeight, 0!))
    '
    Dim hdrDivH As Single: hdrDivH = IIf(hdrBandH > 0!, m_linePtY, 0!)
    Dim sumDivH As Single: sumDivH = IIf(m_showSummaryRow, m_linePtY, 0!)
    Dim sumBandH As Single: sumBandH = IIf(m_showSummaryRow, m_summaryHeight, 0!)
    Dim footDivH As Single: footDivH = IIf(m_showFooter, m_linePtY, 0!)
    Dim footerH As Single: footerH = IIf(m_showFooter, m_footerHeight, 0!)
    Dim bodyTop As Single: bodyTop = SnapY(hdrTop + hdrBandH + hdrDivH)
    '
    ' Anchor bottom bands pixel-sequentially upward from hostInH so 0 sub-pixel gaps appear at any DPI
    Dim footTop As Single: footTop = SnapY(hostInH - footerH)
    Dim footLineTop As Single: footLineTop = IIf(m_showFooter, SnapY(footTop - m_pxToPtY), hostInH)
    Dim bottomLimit As Single: bottomLimit = IIf(m_showFooter, footLineTop, hostInH)
    Dim sumTop As Single: sumTop = IIf(m_showSummaryRow, SnapY(bottomLimit - sumBandH), bottomLimit)
    Dim sumLineTop As Single: sumLineTop = IIf(m_showSummaryRow, SnapY(sumTop - m_pxToPtY), bottomLimit)
    If m_showSummaryRow Then bottomLimit = sumLineTop
    Dim bodyH As Single: bodyH = SnapY(MaxSng(m_rowHeight, bottomLimit - bodyTop))
    '
    ' Built-in Toolbar Band
    If showTools Then
        m_toolbarBg.Move 0!, 0!, hostInW, toolBandH
        m_toolbarBg.BackColor = m_footerBackColor
        m_toolbarBg.Visible = True
        m_toolbarLine.Move 0!, toolBandH, hostInW, toolDivH
        m_toolbarLine.BackColor = m_gridLineColor
        m_toolbarLine.Visible = True
        LayoutToolbarControls hostInW, toolBandH
    Else
        m_toolbarBg.Visible = False
        m_searchFrame.Visible = False
        m_toolbarFrame.Visible = False
        m_toolbarLine.Visible = False
        SetSearchFocused False
    End If
    '
    ' Position main scrollable body frame first so MSForms computes exact InsideWidth/InsideHeight
    With m_bodyFrame
        .Left = rightLeft
        .Top = bodyTop
        .Width = rightW
        .Height = bodyH
    End With
    '
    UpdateBodyScrollBars
    '
    If HasVisibleFlexColumns() Then
        Dim exactDataAvailW As Single
        exactDataAvailW = MaxSng(0!, frozenPaneW - GutterWidthPt()) + m_bodyInW
        If ResolveFlexColumnWidths(exactDataAvailW) Then
            ComputeColumnGeometry MaxSng(24!, hostInW - 54!)
            hasLeftPane = (m_frozenWidthPt > 0!)
            hasFrozenCols = HasFrozenDataColumns()
            freezeSplitW = IIf(hasFrozenCols, SnapX(1.5!), 0!)
            frozenPaneW = m_frozenWidthPt
            If hasLeftPane And frozenPaneW > hostInW - 42! Then frozenPaneW = SnapX(MaxSng(0!, hostInW - 42!))
            rightLeft = SnapX(frozenPaneW + freezeSplitW)
            rightW = SnapX(MaxSng(18!, hostInW - rightLeft))
            With m_bodyFrame
                .Left = rightLeft
                .Top = bodyTop
                .Width = rightW
                .Height = bodyH
            End With
            UpdateBodyScrollBars
        End If
    End If
    '
    Dim bodyInW As Single: bodyInW = m_bodyInW
    Dim bodyInH As Single: bodyInH = m_bodyInH
    '
    ' Header Chrome & Frames
    If hdrBandH > 0! Then
        m_headerBg.Move 0!, hdrTop, hostInW, hdrBandH
        m_headerBg.Visible = True
        '
        If hasLeftPane Then
            m_frozenHeaderFrame.Move 0!, hdrTop, frozenPaneW, hdrBandH
            m_frozenHeaderFrame.ScrollWidth = m_frozenWidthPt
            m_frozenHeaderFrame.Visible = True
            Dim gutW As Single: gutW = GutterWidthPt()
            If gutW > 0! Then
                m_cornerBg.Move 0!, 0!, gutW, hdrBandH
                m_cornerBg.Visible = True
                Dim glH As Single: glH = SnapY(11.25!)
                m_cornerGlyph.Move 0!, SnapY(MaxSng(0.75!, hdrBandH - glH - 1.5!)), SnapX(gutW - m_linePtX), glH
                m_cornerGlyph.Visible = True
                m_cornerRightDiv.Move SnapX(gutW - m_linePtX), 0!, m_linePtX, hdrBandH
                m_cornerRightDiv.BackColor = m_gridLineColor
                m_cornerRightDiv.Visible = True
            Else
                m_cornerBg.Visible = False
                m_cornerGlyph.Visible = False
                m_cornerRightDiv.Visible = False
            End If
        Else
            m_frozenHeaderFrame.Visible = False
            m_cornerBg.Visible = False
            m_cornerGlyph.Visible = False
            m_cornerRightDiv.Visible = False
        End If
        '
        m_headerFrame.Move rightLeft, hdrTop, MaxSng(6!, bodyInW), hdrBandH
        m_headerFrame.ScrollWidth = MaxSng(bodyInW, m_scrollColsWidthPt)
        Dim prevHdrSync As Boolean: prevHdrSync = m_inScrollSync
        m_inScrollSync = True
        m_headerFrame.ScrollLeft = m_bodyFrame.ScrollLeft
        m_inScrollSync = prevHdrSync
        m_headerFrame.Visible = True
        m_hasHeaderPane = True
        '
        m_headerLine.Move 0!, SnapY(hdrTop + hdrBandH), hostInW, hdrDivH
        m_headerLine.BackColor = m_gridLineColor
        m_headerLine.Visible = True
    Else
        m_headerBg.Visible = False
        m_frozenHeaderFrame.Visible = False
        m_cornerBg.Visible = False
        m_cornerGlyph.Visible = False
        m_cornerRightDiv.Visible = False
        m_headerFrame.Visible = False
        m_hasHeaderPane = False
        m_headerLine.Visible = False
    End If
    '
    ' Frozen Left Body Frame (Height matched to m_bodyFrame.InsideHeight so H-ScrollBar aligns!)
    If hasLeftPane Then
        With m_frozenBodyFrame
            .Move 0!, bodyTop, frozenPaneW, MaxSng(6!, bodyInH)
            .ScrollHeight = m_bodyFrame.ScrollHeight
            Dim prevFrzSync As Boolean: prevFrzSync = m_inScrollSync
            m_inScrollSync = True
            .ScrollTop = m_bodyFrame.ScrollTop
            m_inScrollSync = prevFrzSync
            .Visible = True
        End With
        m_hasLeftBodyPane = True
        '
        Dim hBarGap As Single: hBarGap = bodyH - bodyInH
        If hBarGap > 0.25! Then
            m_frozenBottomFiller.Move 0!, SnapY(bodyTop + bodyInH), SnapX(frozenPaneW + freezeSplitW), SnapY(hBarGap)
            m_frozenBottomFiller.BackColor = m_headerBackColor
            m_frozenBottomFiller.Visible = True
        Else
            m_frozenBottomFiller.Visible = False
        End If
        '
        If hasFrozenCols Then
            Dim sumActualLineTop As Single: sumActualLineTop = SnapY(bodyTop + bodyH)
            Dim frzLineBot As Single
            frzLineBot = IIf(m_showSummaryRow, SnapY(sumActualLineTop + m_pxToPtY) + sumBandH, bodyTop + bodyInH)
            m_freezeLine.Move frozenPaneW, hdrTop, freezeSplitW, SnapY(frzLineBot - hdrTop)
            m_freezeLine.BackColor = m_freezeLineColor
            m_freezeLine.Visible = True
            m_freezeLine.ZOrder 0
        Else
            m_freezeLine.Visible = False
        End If
    Else
        m_frozenBodyFrame.Visible = False
        m_hasLeftBodyPane = False
        m_frozenBottomFiller.Visible = False
        m_freezeLine.Visible = False
    End If
    '
    ' Lazy Pinned Summary / Totals Row (above Footer, below Body)
    LayoutSummaryBar hostInW, hasLeftPane, frozenPaneW, rightLeft, bodyInW, SnapY(bodyTop + bodyH), sumDivH, sumBandH
    If hasLeftPane And hasFrozenCols And m_freezeLine.Visible Then m_freezeLine.ZOrder 0
    '
    ' Footer Bar
    If m_showFooter Then
        m_footerLine.Move 0!, footLineTop, hostInW, footDivH
        m_footerLine.BackColor = m_gridLineColor
        m_footerLine.Visible = True
        m_footerLine.ZOrder 0
        m_footerBg.Move 0!, footTop, hostInW, MaxSng(footerH, hostInH - footTop)
        m_footerBg.BackColor = m_footerBackColor
        m_footerBg.Visible = True
        Dim footTxtTop As Single: footTxtTop = SnapY(footTop + (footerH - 11.25!) / 2!)
        Dim leftW As Single: leftW = SnapX(MaxSng(40!, hostInW * 0.56!))
        m_footerLabel.Move SnapX(6!), footTxtTop, leftW, 18!
        m_footerLabel.Visible = True
        m_footerLabel.ZOrder 0
        m_footerRightLabel.Move SnapX(leftW + 6!), footTxtTop, SnapX(MaxSng(20!, hostInW - leftW - 12!)), 18!
        m_footerRightLabel.Visible = True
        m_footerRightLabel.ZOrder 0
    Else
        m_footerLine.Visible = False
        m_footerBg.Visible = False
        m_footerLabel.Visible = False
        m_footerRightLabel.Visible = False
    End If
    '
    EnsureColumnControls hdrBandH
    If m_viewCount > 0 Then RevealVisibleColumns m_bodyFrame.ScrollLeft, bodyInW
    EnsurePoolCapacity PoolTargetSlots(bodyInH)
    PositionStaticHeaderAndGridControls hdrBandH, bodyInH
    SyncOverlayBounds
    m_layoutSyncedBounds = True
End Sub

Private Function PoolTargetSlots(ByVal bodyInH As Single) As Long
    If m_viewCount <= 0 Or m_rowHeight <= 0! Then Exit Function
    Dim maxSlots As Long: maxSlots = Int(bodyInH / m_rowHeight) + 2
    If maxSlots < 4 Then maxSlots = 4
    If (maxSlots And 1) = 1 Then maxSlots = maxSlots + 1
    Dim evenView As Long: evenView = m_viewCount + (m_viewCount And 1)
    PoolTargetSlots = MinLng(maxSlots, evenView)
End Function

Private Function RevealVisibleColumns(ByVal scrollLeftPt As Single, ByVal viewW As Single) As Boolean
    If m_colCount <= 0 Then Exit Function
    Dim leftEdge As Single: leftEdge = scrollLeftPt - 1!
    Dim rightEdge As Single: rightEdge = scrollLeftPt + MaxSng(1!, viewW) + 1!
    Dim c As Long
    For c = 0 To m_colCount - 1
        If Not m_cols(c).Revealed And m_cols(c).Visible And m_cols(c).Width > 0! Then
            If m_cols(c).IsFrozen _
               Or (m_cols(c).Left + m_cols(c).Width > leftEdge And m_cols(c).Left < rightEdge) Then
                m_cols(c).Revealed = True
                RevealVisibleColumns = True
            End If
        End If
    Next c
End Function

Private Sub EnsureHorizontalRevealAt(ByVal targetLeft As Single, ByVal targetTop As Single)
    If m_viewCount <= 0 Or m_poolCount <= 0 Then Exit Sub
    If RevealVisibleColumns(targetLeft, m_bodyInW) Then
        EnsurePoolCapacity m_poolCount
        InvalidatePoolBindings
        RenderAtScrollTarget targetLeft, targetTop
    End If
End Sub

Private Sub UpdateBodyScrollBars()
    Dim rawTotalH As Single: rawTotalH = CSng(m_viewCount) * m_rowHeight
    m_scaledScrollMode = (rawTotalH > MAX_SAFE_SCROLL_PT)
    Dim effScrollH As Single: effScrollH = IIf(m_scaledScrollMode, MAX_SAFE_SCROLL_PT, rawTotalH)
    '
    ' Test scrollbar-free dimensions first to eliminate 2-pass hysteresis & stuck scrollbars,
    ' then run one verification pass against resulting InsideWidth/InsideHeight for induced scrollbars.
    Dim frameW As Single: frameW = m_bodyFrame.Width
    Dim frameH As Single: frameH = m_bodyFrame.Height
    Dim needH As Boolean, needV As Boolean, sb As MSForms.fmScrollBars
    If m_scrollColsWidthPt <= frameW + 0.5! And effScrollH <= frameH + 0.5! Then
        needH = False
        needV = False
        sb = fmScrollBarsNone
        If m_bodyFrame.ScrollBars <> sb Then m_bodyFrame.ScrollBars = sb
    Else
        needH = (m_scrollColsWidthPt > frameW + 0.5!)
        needV = (effScrollH > frameH + 0.5!)
        If needH And needV Then
            sb = fmScrollBarsBoth
        ElseIf needV Then
            sb = fmScrollBarsVertical
        Else
            sb = fmScrollBarsHorizontal
        End If
        If m_bodyFrame.ScrollBars <> sb Then m_bodyFrame.ScrollBars = sb
        '
        ' Check whether the active scrollbar induced overflow on the perpendicular axis
        If Not needH And m_scrollColsWidthPt > m_bodyFrame.InsideWidth + 0.5! Then needH = True
        If Not needV And effScrollH > m_bodyFrame.InsideHeight + 0.5! Then needV = True
        If needH And needV Then
            If m_bodyFrame.ScrollBars <> fmScrollBarsBoth Then m_bodyFrame.ScrollBars = fmScrollBarsBoth
        End If
    End If
    '
    m_bodyFrame.ScrollWidth = IIf(needH, m_scrollColsWidthPt, 0!)
    m_bodyFrame.ScrollHeight = IIf(needV, effScrollH, 0!)
    '
    m_bodyInW = m_bodyFrame.InsideWidth
    m_bodyInH = m_bodyFrame.InsideHeight
    m_maxScrollLeft = IIf(needH, MaxSng(0!, m_scrollColsWidthPt - m_bodyInW), 0!)
    m_maxScrollTop = IIf(needV, MaxSng(0!, effScrollH - m_bodyInH), 0!)
    m_canvasWidthPt = MaxSng(m_bodyInW, m_scrollColsWidthPt)
    m_canvasHeightPt = MaxSng(m_bodyInH, IIf(needV, effScrollH, 0!))
    '
    Dim prevSync As Boolean: prevSync = m_inScrollSync
    m_inScrollSync = True
    If Not needH And m_bodyFrame.ScrollLeft <> 0! Then m_bodyFrame.ScrollLeft = 0!
    If Not needV Then
        If m_bodyFrame.ScrollTop <> 0! Then m_bodyFrame.ScrollTop = 0!
        m_topViewRow = 0
    Else
        If m_bodyFrame.ScrollTop > m_maxScrollTop Then m_bodyFrame.ScrollTop = m_maxScrollTop
    End If
    m_inScrollSync = prevSync
End Sub

Private Sub SyncPaneScrollGeometry()
    If Not m_isInitialized Then Exit Sub
    If HasVisibleFlexColumns() Then
        Dim frzPaneCurW As Single: frzPaneCurW = IIf(m_hasLeftBodyPane, m_frozenBodyFrame.Width, 0!)
        Dim liveAvailW As Single: liveAvailW = MaxSng(0!, frzPaneCurW - GutterWidthPt()) + m_bodyInW
        If ResolveFlexColumnWidths(liveAvailW) Then
            ComputeColumnGeometry MaxSng(24!, m_hostFrame.InsideWidth - 54!)
            If Abs(frzPaneCurW - m_frozenWidthPt) > 0.05! Then
                UpdateLayout
                Exit Sub
            End If
            UpdateBodyScrollBars
            PositionStaticHeaderAndGridControls IIf(m_showHeaders, SnapY(m_headerHeight), 0!), m_bodyInH
            If m_hasSummaryPane And m_summaryBuilt Then
                LayoutPairedGridPane True, m_hasLeftBodyPane, m_frozenSummaryFrame, "FSumDiv_", m_summaryHeight, True _
                    , m_frzSummaryDividers, m_frzSummaryDivCap, m_frzSummaryDivCount, m_summaryZOrderDirty
                LayoutPairedGridPane False, True, m_summaryFrame, "SumDiv_", m_summaryHeight, True _
                    , m_summaryDividers, m_summaryDivCap, m_summaryDivCount, m_summaryZOrderDirty
                If m_summaryZOrderDirty Then RebuildSummaryZOrderStack
            End If
            SyncOverlayBounds
        End If
    End If
    Dim bodyInW As Single: bodyInW = m_bodyInW
    Dim bodyInH As Single: bodyInH = m_bodyInH
    Dim bodyH As Single: bodyH = m_bodyFrame.Height
    Dim bodyTop As Single: bodyTop = m_bodyFrame.Top
    '
    Dim prevPaneSync As Boolean: prevPaneSync = m_inScrollSync
    m_inScrollSync = True
    If m_hasHeaderPane Then
        If Abs(m_headerFrame.Width - MaxSng(6!, bodyInW)) > 0.05! Then
            m_headerFrame.Width = MaxSng(6!, bodyInW)
        End If
        m_headerFrame.ScrollWidth = MaxSng(bodyInW, m_scrollColsWidthPt)
        If Abs(m_headerFrame.ScrollLeft - m_bodyFrame.ScrollLeft) > 0.05! Then
            m_headerFrame.ScrollLeft = m_bodyFrame.ScrollLeft
        End If
    End If
    '
    If m_hasLeftBodyPane Then
        If Abs(m_frozenBodyFrame.Height - MaxSng(6!, bodyInH)) > 0.05! Then
            m_frozenBodyFrame.Height = MaxSng(6!, bodyInH)
        End If
        m_frozenBodyFrame.ScrollHeight = m_bodyFrame.ScrollHeight
        If Abs(m_frozenBodyFrame.ScrollTop - m_bodyFrame.ScrollTop) > 0.05! Then
            m_frozenBodyFrame.ScrollTop = m_bodyFrame.ScrollTop
        End If
        '
        Dim hBarGap As Single: hBarGap = bodyH - bodyInH
        If hBarGap > 0.25! Then
            Dim freezeSplitW As Single: freezeSplitW = IIf(m_hasFrozenDataCols, SnapX(1.5!), 0!)
            MoveControlIfNeeded m_frozenBottomFiller, 0!, SnapY(bodyTop + bodyInH) _
                , SnapX(m_frozenBodyFrame.Width + freezeSplitW), SnapY(hBarGap)
            m_frozenBottomFiller.BackColor = m_headerBackColor
            If Not m_frozenBottomFiller.Visible Then m_frozenBottomFiller.Visible = True
        ElseIf m_frozenBottomFiller.Visible Then
            m_frozenBottomFiller.Visible = False
        End If
        '
        If m_hasFrozenDataCols And m_freezeLine.Visible Then
            Dim sumLineSync As Single: sumLineSync = SnapY(bodyTop + bodyH)
            Dim wantFrzEnd As Single
            wantFrzEnd = IIf(m_showSummaryRow, SnapY(sumLineSync + m_pxToPtY) + m_summaryHeight, bodyTop + bodyInH)
            Dim wantFrzH As Single: wantFrzH = SnapY(wantFrzEnd - m_freezeLine.Top)
            If Abs(m_freezeLine.Height - wantFrzH) > 0.05! Then m_freezeLine.Height = wantFrzH
        End If
    End If
    '
    If m_hasSummaryPane And m_summaryBuilt Then
        If Abs(m_summaryFrame.Width - MaxSng(6!, bodyInW)) > 0.05! Then
            m_summaryFrame.Width = MaxSng(6!, bodyInW)
        End If
        m_summaryFrame.ScrollWidth = MaxSng(bodyInW, m_scrollColsWidthPt)
        If Abs(m_summaryFrame.ScrollLeft - m_bodyFrame.ScrollLeft) > 0.05! Then
            m_summaryFrame.ScrollLeft = m_bodyFrame.ScrollLeft
        End If
        Dim sumCanvasW As Single: sumCanvasW = MaxSng(bodyInW, m_scrollColsWidthPt)
        MoveControlIfNeeded m_summaryOverlay, 0!, 0!, sumCanvasW, m_summaryHeight
    End If
    m_inScrollSync = prevPaneSync
    '
    Dim neededPool As Long: neededPool = PoolTargetSlots(bodyInH)
    If neededPool > m_poolCount Then EnsurePoolCapacity neededPool
End Sub

Private Sub EnsureColumnControls(ByVal hdrBandH As Single)
    If m_colCount > m_headerColCap Then
        ReDim Preserve m_headerLabels(0 To m_colCount - 1)
        ReDim Preserve m_headerSortLabels(0 To m_colCount - 1)
        ReDim Preserve m_filterDropBtnBg(0 To m_colCount - 1)
        ReDim Preserve m_filterDropBtns(0 To m_colCount - 1)
        ReDim Preserve m_colPaneIsFrozen(0 To m_colCount - 1)
        m_headerColCap = m_colCount
    End If
    '
    If hdrBandH <= 0! Then Exit Sub
    '
    Dim c As Long
    Dim targetHdr As MSForms.Frame
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            Dim wantFrozen As Boolean: wantFrozen = m_cols(c).IsFrozen
            Set targetHdr = IIf(wantFrozen, m_frozenHeaderFrame, m_headerFrame)
            '
            If m_colPaneIsFrozen(c) <> wantFrozen Then
                Dim oldHdr As MSForms.Frame: Set oldHdr = IIf(m_colPaneIsFrozen(c), m_frozenHeaderFrame, m_headerFrame)
                If Not m_headerLabels(c) Is Nothing Then
                    oldHdr.Controls.Remove m_headerLabels(c).Name
                    Set m_headerLabels(c) = Nothing
                End If
                If Not m_headerSortLabels(c) Is Nothing Then
                    oldHdr.Controls.Remove m_headerSortLabels(c).Name
                    Set m_headerSortLabels(c) = Nothing
                End If
                If Not m_filterDropBtnBg(c) Is Nothing Then
                    oldHdr.Controls.Remove m_filterDropBtnBg(c).Name
                    Set m_filterDropBtnBg(c) = Nothing
                End If
                If Not m_filterDropBtns(c) Is Nothing Then
                    oldHdr.Controls.Remove m_filterDropBtns(c).Name
                    Set m_filterDropBtns(c) = Nothing
                End If
                m_colPaneIsFrozen(c) = wantFrozen
            End If
            '
            If m_headerLabels(c) Is Nothing Then
                Set m_headerLabels(c) = targetHdr.Controls.Add(PROG_LABEL, m_ctlPrefix & "Hdr_" & c, True)
                With m_headerLabels(c)
                    .BackStyle = fmBackStyleTransparent
                    .BorderStyle = fmBorderStyleNone
                    .WordWrap = False
                    SyncLabelFont m_headerLabels(c)
                    SetFontBoldSafe .Font, True
                End With
                m_colPaneIsFrozen(c) = wantFrozen
                m_headerZOrderDirty = True
            End If
        End If
    Next c
End Sub

Private Sub CreateSlotCellLabel(ByVal slotIdx As Long, ByVal colIdx As Long, ByVal isFrozen As Boolean)
    Dim destFrame As MSForms.Frame
    Set destFrame = IIf(isFrozen, m_frozenBodyFrame, m_bodyFrame)
    Dim lbl As MSForms.Label
    Set lbl = destFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "Cell_" & slotIdx & "_" & colIdx, False)
    Set m_pool(slotIdx).Cells(colIdx) = lbl
    lbl.BackStyle = fmBackStyleTransparent
    lbl.WordWrap = False
    Dim fnt As MSForms.NewFont: Set fnt = lbl.Font
    If fnt.Name <> m_fontName Then fnt.Name = m_fontName
    If Abs(fnt.Size - m_fontSize) > 0.05! Then fnt.Size = m_fontSize
    Set m_pool(slotIdx).CellFonts(colIdx) = fnt
    If m_fontBold Or m_fontItalic Or m_fontUnderline Or m_fontStrikethrough Then
        ApplyFontFlagsSafe fnt, m_fontBold, m_fontItalic, m_fontUnderline, m_fontStrikethrough
    End If
    m_pool(slotIdx).CellCache(colIdx).WidthPt = -1!
    m_pool(slotIdx).CellCache(colIdx).Visible = False
    m_pool(slotIdx).CellPaneIsFrozen(colIdx) = isFrozen
    m_bodyZOrderDirty = True
End Sub

Private Sub EnsurePoolCapacity(ByVal targetSlots As Long)
    Dim grewPool As Boolean: grewPool = (targetSlots > m_poolCount)
    If grewPool Then
        ReDim Preserve m_pool(0 To targetSlots - 1)
    End If
    '
    Dim s As Long, c As Long
    Dim maxSlots As Long: maxSlots = IIf(grewPool, targetSlots, m_poolCount)
    '
    For s = 0 To maxSlots - 1
        If grewPool Then m_pool(s).BoundViewRow = -1
        If s >= m_poolCount Then
            m_pool(s).FrzBandCache.WidthPt = -1!
            m_pool(s).FrzHLineCache.WidthPt = -1!
            m_pool(s).RowBandCache.WidthPt = -1!
            m_pool(s).HLineCache.WidthPt = -1!
        End If
        '
        If m_colCount > m_pool(s).CellCapCount Then
            Dim prevCap As Long: prevCap = m_pool(s).CellCapCount
            ReDim Preserve m_pool(s).CellBgs(0 To m_colCount - 1)
            ReDim Preserve m_pool(s).CellBgCache(0 To m_colCount - 1)
            ReDim Preserve m_pool(s).CellShapes(0 To m_colCount - 1)
            ReDim Preserve m_pool(s).CellShapeCache(0 To m_colCount - 1)
            ReDim Preserve m_pool(s).Cells(0 To m_colCount - 1)
            ReDim Preserve m_pool(s).CellFonts(0 To m_colCount - 1)
            ReDim Preserve m_pool(s).CellCache(0 To m_colCount - 1)
            ReDim Preserve m_pool(s).CellPaneIsFrozen(0 To m_colCount - 1)
            For c = prevCap To m_colCount - 1
                m_pool(s).CellBgCache(c).WidthPt = -1!
                m_pool(s).CellShapeCache(c).WidthPt = -1!
                m_pool(s).CellCache(c).WidthPt = -1!
                m_pool(s).CellPaneIsFrozen(c) = m_cols(c).IsFrozen
            Next c
            m_pool(s).CellCapCount = m_colCount
        End If
        '
        For c = 0 To m_colCount - 1
            Dim wantFrozen As Boolean: wantFrozen = m_cols(c).IsFrozen
            If m_pool(s).CellPaneIsFrozen(c) <> wantFrozen Then
                Dim prevFrame As MSForms.Frame
                Set prevFrame = IIf(m_pool(s).CellPaneIsFrozen(c), m_frozenBodyFrame, m_bodyFrame)
                If Not m_pool(s).CellBgs(c) Is Nothing Then
                    prevFrame.Controls.Remove m_pool(s).CellBgs(c).Name
                    Set m_pool(s).CellBgs(c) = Nothing
                    m_pool(s).CellBgCache(c).WidthPt = -1!
                    m_pool(s).CellBgCache(c).Visible = False
                End If
                If Not m_pool(s).CellShapes(c) Is Nothing Then
                    prevFrame.Controls.Remove m_pool(s).CellShapes(c).Name
                    Set m_pool(s).CellShapes(c) = Nothing
                    m_pool(s).CellShapeCache(c).WidthPt = -1!
                    m_pool(s).CellShapeCache(c).Visible = False
                End If
                If Not m_pool(s).Cells(c) Is Nothing Then
                    prevFrame.Controls.Remove m_pool(s).Cells(c).Name
                    Set m_pool(s).CellFonts(c) = Nothing
                    Set m_pool(s).Cells(c) = Nothing
                    m_pool(s).CellCache(c).WidthPt = -1!
                    m_pool(s).CellCache(c).Visible = False
                End If
                m_pool(s).CellPaneIsFrozen(c) = wantFrozen
                m_pool(s).BoundViewRow = -1
            End If
            '
            If m_cols(c).Visible And m_cols(c).Width > 0! And m_cols(c).Revealed Then
                If m_cols(c).ColType <> lbColColorSwatch And m_cols(c).ColType <> lbColCheckBox Then
                    If m_pool(s).Cells(c) Is Nothing Then
                        CreateSlotCellLabel s, c, wantFrozen
                        m_pool(s).BoundViewRow = -1
                    End If
                End If
            End If
        Next c
    Next s
    '
    If targetSlots > m_poolCount Then m_poolCount = targetSlots
End Sub

Private Function HasHeaderFilterButton(ByVal Col As Long) As Boolean
    If Not m_showHeaders Or Not m_showFilters Then Exit Function
    If Col < 0 Or Col >= m_colCount Then Exit Function
    If Not m_cols(Col).Visible Or m_cols(Col).ColType = lbColColorSwatch Then Exit Function
    HasHeaderFilterButton = (m_cols(Col).Width >= SnapX(21!))
End Function

Private Sub LayoutPairedGridPane(ByVal isFrozenPane As Boolean _
                               , ByVal enableLines As Boolean _
                               , ByVal destFrame As MSForms.Frame _
                               , ByVal ctlTag As String _
                               , ByVal spanHeightPt As Single _
                               , ByVal wantVis As Boolean _
                               , ByRef gridArr() As MSForms.Label _
                               , ByRef gridCap As Long _
                               , ByRef gridUsed As Long _
                               , ByRef zDirty As Boolean)
    Dim k As Long
    If Not enableLines Or m_colCount <= 0 Then
        For k = 0 To gridCap - 1
            If Not gridArr(k) Is Nothing Then
                If gridArr(k).Visible Then gridArr(k).Visible = False
            End If
        Next k
        gridUsed = 0
        Exit Sub
    End If
    '
    Dim visCols() As Long
    ReDim visCols(0 To m_colCount - 1)
    Dim visCnt As Long, c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! And m_cols(c).IsFrozen = isFrozenPane Then
            visCols(visCnt) = c
            visCnt = visCnt + 1
        End If
    Next c
    '
    If visCnt <= 0 Then
        For k = 0 To gridCap - 1
            If Not gridArr(k) Is Nothing Then
                If gridArr(k).Visible Then gridArr(k).Visible = False
            End If
        Next k
        gridUsed = 0
        Exit Sub
    End If
    '
    Dim needBoxes As Long: needBoxes = (visCnt + 1) \ 2
    If needBoxes > gridCap Then
        ReDim Preserve gridArr(0 To needBoxes - 1)
        gridCap = needBoxes
    End If
    '
    Dim boxTop As Single: boxTop = -m_linePtY
    Dim boxH As Single: boxH = SnapY(spanHeightPt + 2! * m_linePtY)
    Dim pairOffset As Long: pairOffset = 1 - (visCnt And 1)
    '
    For k = 0 To needBoxes - 1
        Dim colIdx As Long: colIdx = visCols(2 * k + pairOffset)
        If gridArr(k) Is Nothing Then
            Set gridArr(k) = destFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & ctlTag & k, False)
            InitHollowBox gridArr(k), m_gridLineColor
            zDirty = True
        End If
        With gridArr(k)
            MoveControlIfNeeded gridArr(k), SnapX(m_cols(colIdx).Left - m_linePtX), boxTop _
                , SnapX(m_cols(colIdx).Width + m_linePtX), boxH
            If .BorderColor <> m_gridLineColor Then .BorderColor = m_gridLineColor
            If .Visible <> wantVis Then .Visible = wantVis
        End With
    Next k
    '
    For k = needBoxes To gridCap - 1
        If Not gridArr(k) Is Nothing Then
            If gridArr(k).Visible Then gridArr(k).Visible = False
        End If
    Next k
    gridUsed = needBoxes
End Sub

Private Sub CreateHeaderFilterBtnPair(ByVal Col As Long)
    Dim targetHdr As MSForms.Frame
    Set targetHdr = IIf(m_cols(Col).IsFrozen, m_frozenHeaderFrame, m_headerFrame)
    Set m_filterDropBtnBg(Col) = targetHdr.Controls.Add(PROG_LABEL, m_ctlPrefix & "HFltBg_" & Col, False)
    With m_filterDropBtnBg(Col)
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(203, 213, 225)
        .Caption = vbNullString
    End With
    Set m_filterDropBtns(Col) = targetHdr.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltBtn_" & Col, False)
    With m_filterDropBtns(Col)
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = RGB(100, 116, 139)
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        #If Mac Then
            .Caption = "v"
        #Else
            .Caption = ChrW$(&H25BC)
        #End If
        SyncHeaderFilterBtnFont m_filterDropBtns(Col)
    End With
    m_headerZOrderDirty = True
End Sub

Private Sub PositionStaticHeaderAndGridControls(ByVal hdrBandH As Single, ByVal bodyInH As Single)
    Dim c As Long
    Dim showVGrid As Boolean: showVGrid = ((m_gridLines And lbGridVertical) <> 0)
    Dim btnSz As Single: btnSz = SnapX(FLT_BTN_SIZE_PT)
    Dim btnTop As Single: btnTop = SnapY(MaxSng(0.75!, (m_headerHeight - btnSz) / 2!))
    '
    For c = 0 To m_colCount - 1
        If Not m_cols(c).Visible Or m_cols(c).Width <= 0! Or hdrBandH <= 0! Then
            If c < m_headerColCap Then
                If Not m_headerLabels(c) Is Nothing Then
                    If m_headerLabels(c).Visible Then m_headerLabels(c).Visible = False
                End If
                If Not m_headerSortLabels(c) Is Nothing Then
                    If m_headerSortLabels(c).Visible Then m_headerSortLabels(c).Visible = False
                End If
                If Not m_filterDropBtnBg(c) Is Nothing Then
                    If m_filterDropBtnBg(c).Visible Then m_filterDropBtnBg(c).Visible = False
                    If m_filterDropBtns(c).Visible Then m_filterDropBtns(c).Visible = False
                End If
            End If
        ElseIf c < m_headerColCap Then
            If Not m_headerLabels(c) Is Nothing Then
                Dim cLeft As Single: cLeft = m_cols(c).Left
                Dim cWidth As Single: cWidth = m_cols(c).Width
                '
                If Not m_headerLabels(c).Visible Then m_headerLabels(c).Visible = True
                '
                If HasHeaderFilterButton(c) Then
                    If m_filterDropBtnBg(c) Is Nothing Then CreateHeaderFilterBtnPair c
                    Dim btnLeft As Single: btnLeft = SnapX(cLeft + cWidth - 3.75! - btnSz)
                    MoveControlIfNeeded m_filterDropBtnBg(c), btnLeft, btnTop, btnSz, btnSz
                    If Not m_filterDropBtnBg(c).Visible Then m_filterDropBtnBg(c).Visible = True
                    '
                    MoveControlIfNeeded m_filterDropBtns(c), btnLeft, SnapY(btnTop + 3!), btnSz, SnapY(9.75!)
                    If Not m_filterDropBtns(c).Visible Then m_filterDropBtns(c).Visible = True
                ElseIf Not m_filterDropBtnBg(c) Is Nothing Then
                    If m_filterDropBtnBg(c).Visible Then m_filterDropBtnBg(c).Visible = False
                    If m_filterDropBtns(c).Visible Then m_filterDropBtns(c).Visible = False
                End If
            End If
        End If
    Next c
    '
    ' Hide any trailing column controls left over when ColumnCount was reduced
    For c = m_colCount To m_headerColCap - 1
        If Not m_headerLabels(c) Is Nothing Then
            If m_headerLabels(c).Visible Then m_headerLabels(c).Visible = False
        End If
        If Not m_headerSortLabels(c) Is Nothing Then
            If m_headerSortLabels(c).Visible Then m_headerSortLabels(c).Visible = False
        End If
        If Not m_filterDropBtnBg(c) Is Nothing Then
            If m_filterDropBtnBg(c).Visible Then m_filterDropBtnBg(c).Visible = False
            If m_filterDropBtns(c).Visible Then m_filterDropBtns(c).Visible = False
        End If
    Next c
    '
    ' Paired 2-column hollow header dividers & vertical gridlines (lazy: Ceil(VisCols/2) per pane!)
    Dim showHdrDivs As Boolean: showHdrDivs = (hdrBandH > 0!)
    LayoutPairedGridPane True, showHdrDivs And m_hasLeftBodyPane, m_frozenHeaderFrame, "FHDiv_", hdrBandH, showHdrDivs, m_frzHeaderDividers, m_frzHeaderDivCap, m_frzHeaderDivCount, m_headerZOrderDirty
    LayoutPairedGridPane False, showHdrDivs, m_headerFrame, "HDiv_", hdrBandH, showHdrDivs, m_headerDividers, m_headerDivCap, m_headerDivCount, m_headerZOrderDirty
    LayoutPairedGridPane True, showVGrid And m_hasLeftBodyPane, m_frozenBodyFrame, "FVGrid_", m_canvasHeightPt, (m_viewCount > 0), m_frzVertGridLines, m_frzVertGridCap, m_frzVertGridCount, m_bodyZOrderDirty
    LayoutPairedGridPane False, showVGrid, m_bodyFrame, "VGrid_", m_canvasHeightPt, (m_viewCount > 0), m_vertGridLines, m_vertGridCap, m_vertGridCount, m_bodyZOrderDirty
    '
    InvalidatePoolBindings
End Sub

Private Sub MoveControlIfNeeded(ByVal ctl As Object, ByVal lPt As Single, ByVal tPt As Single, ByVal wPt As Single, ByVal hPt As Single)
    If Abs(ctl.Left - lPt) > 0.05! Or Abs(ctl.Top - tPt) > 0.05! Or Abs(ctl.Width - wPt) > 0.05! Or Abs(ctl.Height - hPt) > 0.05! Then
        ctl.Move lPt, tPt, wPt, hPt
    End If
End Sub

Private Sub SyncOverlayBounds()
    If m_frozenHeaderFrame.Visible Then
        MoveControlIfNeeded m_frozenHeaderOverlay, 0!, 0!, m_frozenHeaderFrame.InsideWidth, m_frozenHeaderFrame.InsideHeight
    End If
    If m_hasHeaderPane Then
        MoveControlIfNeeded m_headerOverlay, 0!, 0!, MaxSng(m_headerFrame.InsideWidth, m_scrollColsWidthPt), m_headerFrame.InsideHeight
    End If
    If m_hasLeftBodyPane Then
        MoveControlIfNeeded m_frozenBodyOverlay, 0!, 0!, m_frozenBodyFrame.InsideWidth, m_canvasHeightPt
    End If
    MoveControlIfNeeded m_bodyOverlay, 0!, 0!, m_canvasWidthPt, m_canvasHeightPt
    '
    Dim k As Long
    Dim showVGrid As Boolean: showVGrid = ((m_gridLines And lbGridVertical) <> 0 And m_viewCount > 0)
    If showVGrid Then
        Dim wantVGridH As Single: wantVGridH = SnapY(m_canvasHeightPt + 2! * m_linePtY)
        For k = 0 To m_frzVertGridCount - 1
            If Not m_frzVertGridLines(k) Is Nothing Then
                If Abs(m_frzVertGridLines(k).Height - wantVGridH) > 0.1! Then
                    m_frzVertGridLines(k).Height = wantVGridH
                End If
            End If
        Next k
        For k = 0 To m_vertGridCount - 1
            If Not m_vertGridLines(k) Is Nothing Then
                If Abs(m_vertGridLines(k).Height - wantVGridH) > 0.1! Then
                    m_vertGridLines(k).Height = wantVGridH
                End If
            End If
        Next k
    End If
End Sub

' Maintains a strict 10-layer Z-order stack across both body panes whenever new pooled/lazy controls are created,
' so scrolling, hovering, and 2D cell-range drags execute ZERO .ZOrder 0 calls per tick!
Private Sub RebuildBodyZOrderStack()
    Dim s As Long, c As Long, k As Long
    '
    ' 1. Global gutter base, gutter hover, and gutter active/selection span
    If Not m_gutterBaseBg Is Nothing Then m_gutterBaseBg.ZOrder 0
    If Not m_gutterHoverBox Is Nothing Then m_gutterHoverBox.ZOrder 0
    If Not m_gutterSpanBox Is Nothing Then m_gutterSpanBox.ZOrder 0
    '
    ' 2. Pooled row background bands (odd zebra, custom row bg, and full-row selection)
    For s = 0 To m_poolCount - 1
        If Not m_pool(s).FrozenRowBand Is Nothing Then m_pool(s).FrozenRowBand.ZOrder 0
        If Not m_pool(s).RowBand Is Nothing Then m_pool(s).RowBand.ZOrder 0
    Next s
    '
    ' 3. Global hover row bands
    If Not m_frozenHoverBand Is Nothing Then m_frozenHoverBand.ZOrder 0
    If Not m_hoverBand Is Nothing Then m_hoverBand.ZOrder 0
    '
    ' 4. Pooled custom cell backgrounds
    For s = 0 To m_poolCount - 1
        For c = 0 To m_pool(s).CellCapCount - 1
            If Not m_pool(s).CellBgs(c) Is Nothing Then m_pool(s).CellBgs(c).ZOrder 0
        Next c
    Next s
    '
    ' 5. Global 2D cell-range selection tint & Excel anchor cell background
    If Not m_frozenSelRangeBox Is Nothing Then m_frozenSelRangeBox.ZOrder 0
    If Not m_selRangeBox Is Nothing Then m_selRangeBox.ZOrder 0
    If Not m_frozenActCellBg Is Nothing Then m_frozenActCellBg.ZOrder 0
    If Not m_actCellBg Is Nothing Then m_actCellBg.ZOrder 0
    '
    ' 6. Gridlines (2-row H-grid boxes, bottom cap lines, right border mask, gutter divider, 2-col V-grid boxes)
    For s = 0 To m_poolCount - 1
        If Not m_pool(s).FrozenHorzLine Is Nothing Then m_pool(s).FrozenHorzLine.ZOrder 0
        If Not m_pool(s).HorzLine Is Nothing Then m_pool(s).HorzLine.ZOrder 0
    Next s
    If Not m_frozenBottomGridLine Is Nothing Then m_frozenBottomGridLine.ZOrder 0
    If Not m_bottomGridLine Is Nothing Then m_bottomGridLine.ZOrder 0
    If Not m_rightMaskStrip Is Nothing Then m_rightMaskStrip.ZOrder 0
    If Not m_gutterRightLine Is Nothing Then m_gutterRightLine.ZOrder 0
    For k = 0 To m_frzVertGridCap - 1
        If Not m_frzVertGridLines(k) Is Nothing Then m_frzVertGridLines(k).ZOrder 0
    Next k
    For k = 0 To m_vertGridCap - 1
        If Not m_vertGridLines(k) Is Nothing Then m_vertGridLines(k).ZOrder 0
    Next k
    '
    ' 7. Pooled cell shapes (swatches, badge boxes, checkbox boxes, data bars)
    For s = 0 To m_poolCount - 1
        For c = 0 To m_pool(s).CellCapCount - 1
            If Not m_pool(s).CellShapes(c) Is Nothing Then m_pool(s).CellShapes(c).ZOrder 0
        Next c
    Next s
    '
    ' 8. Pooled cell text labels & empty-state message
    For s = 0 To m_poolCount - 1
        For c = 0 To m_pool(s).CellCapCount - 1
            If Not m_pool(s).Cells(c) Is Nothing Then m_pool(s).Cells(c).ZOrder 0
        Next c
    Next s
    If Not m_emptyLabel Is Nothing Then m_emptyLabel.ZOrder 0
    '
    ' 9. Global active-row & active-cell hollow outlines
    If Not m_frozenActRowBox Is Nothing Then m_frozenActRowBox.ZOrder 0
    If Not m_actRowBox Is Nothing Then m_actRowBox.ZOrder 0
    If Not m_frozenActiveCellBox Is Nothing Then m_frozenActiveCellBox.ZOrder 0
    If Not m_activeCellBox Is Nothing Then m_activeCellBox.ZOrder 0
    '
    ' 10. Quadrant hit-test overlays & active inline editor
    If Not m_frozenHeaderOverlay Is Nothing Then m_frozenHeaderOverlay.ZOrder 0
    If Not m_headerOverlay Is Nothing Then m_headerOverlay.ZOrder 0
    If Not m_frozenBodyOverlay Is Nothing Then m_frozenBodyOverlay.ZOrder 0
    If Not m_bodyOverlay Is Nothing Then m_bodyOverlay.ZOrder 0
    If m_inputState.Active And Not m_inputBox Is Nothing Then m_inputBox.ZOrder 0
    '
    m_bodyZOrderDirty = False
End Sub

Private Sub EnsureOverlayTopZOrder()
    If Not m_frozenActRowBox Is Nothing Then m_frozenActRowBox.ZOrder 0
    If Not m_actRowBox Is Nothing Then m_actRowBox.ZOrder 0
    If Not m_frozenActiveCellBox Is Nothing Then m_frozenActiveCellBox.ZOrder 0
    If Not m_activeCellBox Is Nothing Then m_activeCellBox.ZOrder 0
    If Not m_frozenHeaderOverlay Is Nothing Then m_frozenHeaderOverlay.ZOrder 0
    If Not m_headerOverlay Is Nothing Then m_headerOverlay.ZOrder 0
    If Not m_frozenBodyOverlay Is Nothing Then m_frozenBodyOverlay.ZOrder 0
    If Not m_bodyOverlay Is Nothing Then m_bodyOverlay.ZOrder 0
    If m_inputState.Active And Not m_inputBox Is Nothing Then m_inputBox.ZOrder 0
End Sub

'===============================================================================
' Header, Viewport & Dynamic RectPool Rendering
'===============================================================================
Private Sub RefreshAll()
    If Not m_isInitialized Then Exit Sub
    RefreshToolbar
    RefreshHeadersAndFilters
    RefreshViewport True
    RefreshSummaryRow
    RefreshFooter
End Sub

Private Sub RebuildHeaderZOrderStack()
    Dim c As Long, k As Long
    If Not m_cornerBg Is Nothing Then m_cornerBg.ZOrder 0
    If Not m_cornerGlyph Is Nothing Then m_cornerGlyph.ZOrder 0
    If Not m_cornerRightDiv Is Nothing Then m_cornerRightDiv.ZOrder 0
    For c = 0 To m_headerColCap - 1
        If Not m_headerLabels(c) Is Nothing Then m_headerLabels(c).ZOrder 0
        If Not m_headerSortLabels(c) Is Nothing Then m_headerSortLabels(c).ZOrder 0
    Next c
    For k = 0 To m_frzHeaderDivCap - 1
        If Not m_frzHeaderDividers(k) Is Nothing Then m_frzHeaderDividers(k).ZOrder 0
    Next k
    For k = 0 To m_headerDivCap - 1
        If Not m_headerDividers(k) Is Nothing Then m_headerDividers(k).ZOrder 0
    Next k
    For c = 0 To m_headerColCap - 1
        If Not m_filterDropBtnBg(c) Is Nothing Then m_filterDropBtnBg(c).ZOrder 0
        If Not m_filterDropBtns(c) Is Nothing Then m_filterDropBtns(c).ZOrder 0
    Next c
    If Not m_frozenHeaderOverlay Is Nothing Then m_frozenHeaderOverlay.ZOrder 0
    If Not m_headerOverlay Is Nothing Then m_headerOverlay.ZOrder 0
    m_headerZOrderDirty = False
End Sub

Private Sub RefreshHeadersAndFilters()
    If Not m_showHeaders Then Exit Sub
    '
    Dim c As Long
    Dim hdrTextTop As Single: hdrTextTop = SnapY((m_headerHeight - m_measuredTextHeight) / 2!)
    If hdrTextTop < 0! Then hdrTextTop = 0!
    If m_sortCount > 0 Then EnsureMeasureLabel
    '
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! And c < m_headerColCap Then
            If Not m_headerLabels(c) Is Nothing Then
                LayoutHeaderCellAndSort c, hdrTextTop
                If HasHeaderFilterButton(c) Then PaintHeaderFilterButton c
            End If
        End If
    Next c
    '
    PaintCornerSelectAll
    If m_headerZOrderDirty Then RebuildHeaderZOrderStack
End Sub

Private Sub PaintCornerSelectAll()
    If Not m_showHeaders Or Not m_showRowSelector Then Exit Sub
    If m_cornerBg Is Nothing Or m_cornerGlyph Is Nothing Then Exit Sub
    '
    Dim allSel As Boolean
    If m_viewCount > 0 And Not m_hasCellSelection And m_selectedSourceCount >= m_viewCount Then
        allSel = (Me.SelectionCount = m_viewCount)
    End If
    Dim bgCol As Long, fgCol As Long
    If allSel Then
        bgCol = BlendColor(m_headerBackColor, m_selectionColor, 0.25!)
        fgCol = m_selectionColor
    ElseIf m_hoverCorner Then
        bgCol = RGB(226, 232, 240)
        fgCol = m_headerForeColor
    Else
        bgCol = m_headerBackColor
        fgCol = RGB(148, 163, 184)
    End If
    If bgCol <> m_cornerLastBg Then
        m_cornerBg.BackColor = bgCol
        m_cornerLastBg = bgCol
    End If
    If fgCol <> m_cornerLastFg Then
        m_cornerGlyph.ForeColor = fgCol
        m_cornerLastFg = fgCol
    End If
End Sub

Private Sub SetHoverCorner(ByVal isHov As Boolean)
    If m_hoverCorner = isHov Then Exit Sub
    m_hoverCorner = isHov
    PaintCornerSelectAll
End Sub

Private Sub PaintHeaderFilterButton(ByVal Col As Long)
    If Col < 0 Or Col >= m_headerColCap Then Exit Sub
    If m_filterDropBtnBg(Col) Is Nothing Or m_filterDropBtns(Col) Is Nothing Then Exit Sub
    If Not m_filterDropBtnBg(Col).Visible Then Exit Sub
    '
    Dim isFiltered As Boolean: isFiltered = IsColumnFiltered(Col)
    Dim isOpen As Boolean: isOpen = (m_fltDropOpen And m_fltDropMode = dpmFilter And m_fltDropCol = Col)
    Dim isHov As Boolean: isHov = (m_hoverFilterBtnCol = Col)
    '
    Dim bgCol As Long, bdCol As Long, fgCol As Long
    If isFiltered Then
        bgCol = IIf(isHov, RGB(29, 78, 216), m_selectionColor)
        bdCol = bgCol
        fgCol = RGB(255, 255, 255)
    ElseIf isOpen Then
        bgCol = RGB(219, 234, 254)
        bdCol = m_selectionColor
        fgCol = RGB(29, 78, 216)
    ElseIf isHov Then
        bgCol = RGB(226, 232, 240)
        bdCol = RGB(148, 163, 184)
        fgCol = m_foreColor
    Else
        bgCol = RGB(255, 255, 255)
        bdCol = RGB(203, 213, 225)
        fgCol = RGB(100, 116, 139)
    End If
    '
    If m_filterDropBtnBg(Col).BackColor <> bgCol Then m_filterDropBtnBg(Col).BackColor = bgCol
    If m_filterDropBtnBg(Col).BorderColor <> bdCol Then m_filterDropBtnBg(Col).BorderColor = bdCol
    If m_filterDropBtns(Col).ForeColor <> fgCol Then m_filterDropBtns(Col).ForeColor = fgCol
End Sub

Private Sub SetHoverFilterBtn(ByVal newCol As Long)
    If newCol = m_hoverFilterBtnCol Then Exit Sub
    Dim prevCol As Long: prevCol = m_hoverFilterBtnCol
    m_hoverFilterBtnCol = newCol
    If prevCol >= 0 And prevCol < m_colCount Then PaintHeaderFilterButton prevCol
    If newCol >= 0 And newCol < m_colCount Then PaintHeaderFilterButton newCol
End Sub

Private Function HitTestHeaderFilterBtn(ByVal inFrozenPane As Boolean, ByVal paneX As Single, ByVal Y As Single) As Long
    HitTestHeaderFilterBtn = -1
    If Not m_showHeaders Or Not m_showFilters Then Exit Function
    If Y < 0! Or Y > m_headerHeight Then Exit Function
    '
    Dim hitCol As Long: hitCol = HitTestColumn(inFrozenPane, paneX)
    If hitCol < 0 Or hitCol >= m_headerColCap Then Exit Function
    If Not HasHeaderFilterButton(hitCol) Then Exit Function
    If m_filterDropBtnBg(hitCol) Is Nothing Then Exit Function
    '
    With m_filterDropBtnBg(hitCol)
        If paneX >= .Left And paneX <= .Left + .Width Then
            If Y >= .Top And Y <= .Top + .Height Then
                HitTestHeaderFilterBtn = hitCol
            End If
        End If
    End With
End Function

Private Sub LayoutHeaderCellAndSort(ByVal Col As Long, ByVal hdrTextTop As Single)
    Dim cLeft As Single: cLeft = m_cols(Col).Left
    Dim cWidth As Single: cWidth = m_cols(Col).Width
    Dim hdrH As Single: hdrH = MaxSng(36!, m_cellLabelHeightPt)
    Dim sIdx As Long: sIdx = GetColumnSortRuleIndex(Col)
    '
    Dim usableLeft As Single: usableLeft = SnapX(cLeft + m_padLeft)
    Dim usableRight As Single
    If HasHeaderFilterButton(Col) Then
        usableRight = SnapX(cLeft + cWidth - 3.75! - SnapX(FLT_BTN_SIZE_PT) - 2.25!)
    Else
        usableRight = SnapX(cLeft + cWidth - m_padRight)
    End If
    Dim usableW As Single: usableW = MaxSng(4!, usableRight - usableLeft)
    '
    With m_headerLabels(Col)
        If .Caption <> m_cols(Col).Header Then .Caption = m_cols(Col).Header
        If .ForeColor <> m_headerForeColor Then .ForeColor = m_headerForeColor
        If .TextAlign <> m_cols(Col).Align Then .TextAlign = m_cols(Col).Align
    End With
    '
    If sIdx < 0 Then
        If Not m_headerSortLabels(Col) Is Nothing Then
            If m_headerSortLabels(Col).Visible Then m_headerSortLabels(Col).Visible = False
        End If
        MoveControlIfNeeded m_headerLabels(Col), usableLeft, hdrTextTop, usableW, hdrH
        Exit Sub
    End If
    '
    If m_headerSortLabels(Col) Is Nothing Then
        Dim targetHdr As MSForms.Frame
        Set targetHdr = IIf(m_cols(Col).IsFrozen, m_frozenHeaderFrame, m_headerFrame)
        Set m_headerSortLabels(Col) = targetHdr.Controls.Add(PROG_LABEL, m_ctlPrefix & "HSrt_" & Col, False)
        With m_headerSortLabels(Col)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .WordWrap = False
            SyncSortArrowFont m_headerSortLabels(Col)
        End With
        m_headerZOrderDirty = True
    End If
    '
    Dim arrow As String
    #If Mac Then
        arrow = IIf(m_sortRules(sIdx).Direction = lbSortAscending, "^", "v")
    #Else
        arrow = IIf(m_sortRules(sIdx).Direction = lbSortAscending, ChrW$(&H25B2), ChrW$(&H25BC))
    #End If
    If m_sortCount > 1 Then arrow = arrow & CStr(sIdx + 1)
    '
    Dim sortW As Single: sortW = SnapX(IIf(m_sortCount > 1, 13.5!, 8.25!))
    Dim availW As Single: availW = MaxSng(4!, usableW - sortW - 0.75!)
    Dim sortTop As Single: sortTop = SnapY(hdrTextTop + 1.5!)
    '
    SetFontBoldSafe m_measureLabel.Font, True
    m_measureLabel.Caption = m_cols(Col).Header
    Dim tw As Single: tw = m_measureLabel.Width
    SetFontBoldSafe m_measureLabel.Font, m_fontBold
    '
    Dim sortLeft As Single
    Select Case m_cols(Col).Align
        Case fmTextAlignRight
            MoveControlIfNeeded m_headerLabels(Col), usableLeft, hdrTextTop, availW, hdrH
            sortLeft = SnapX(MaxSng(usableLeft, usableRight - sortW + 0.75!))
        '
        Case fmTextAlignCenter
            Dim shiftL As Single: shiftL = SnapX(sortW / 2!)
            MoveControlIfNeeded m_headerLabels(Col) _
                , SnapX(MaxSng(cLeft + 1.5!, usableLeft - shiftL)), hdrTextTop _
                , usableW, hdrH
            sortLeft = SnapX(ClampSng(usableLeft + (usableW + tw - sortW) / 2! + 1.5! _
                , usableLeft, MaxSng(usableLeft, usableRight - sortW)))
        '
        Case Else
            MoveControlIfNeeded m_headerLabels(Col), usableLeft, hdrTextTop, availW, hdrH
            sortLeft = SnapX(ClampSng(usableLeft + tw + 2.25! _
                , usableLeft, MaxSng(usableLeft, usableRight - sortW)))
    End Select
    '
    With m_headerSortLabels(Col)
        MoveControlIfNeeded m_headerSortLabels(Col), sortLeft, sortTop, sortW, hdrH
        If .Caption <> arrow Then .Caption = arrow
        If .ForeColor <> m_headerForeColor Then .ForeColor = m_headerForeColor
        If Not .Visible Then .Visible = True
    End With
End Sub

Private Function GetColumnSortRuleIndex(ByVal Col As Long) As Long
    Dim s As Long
    For s = 0 To m_sortCount - 1
        If m_sortRules(s).Col = Col Then
            GetColumnSortRuleIndex = s
            Exit Function
        End If
    Next s
    GetColumnSortRuleIndex = -1
End Function

Private Sub RefreshFooter()
    If Not m_showFooter Or m_footerLabel Is Nothing Then Exit Sub
    Dim msg As String
    Dim aggRightText As String
    If m_viewCount = m_totalRows Then
        msg = Format$(m_totalRows, "#,##0") & IIf(m_totalRows = 1, " row", " rows")
    Else
        msg = "Showing " & Format$(m_viewCount, "#,##0") & " of " & Format$(m_totalRows, "#,##0") & " rows"
    End If
    If Me.HasCellSelection And (m_selRow1 < m_selRow2 Or m_selCol1 < m_selCol2) Then
        Dim visSelCols As Long, sc As Long
        For sc = m_selCol1 To m_selCol2
            If m_cols(sc).Visible And m_cols(sc).Width > 0! Then visSelCols = visSelCols + 1
        Next sc
        If visSelCols > 0 Then
            Dim selRCount As Long: selRCount = m_selRow2 - m_selRow1 + 1
            Dim cellTotalDbl As Double: cellTotalDbl = CDbl(selRCount) * CDbl(visSelCols)
            If cellTotalDbl >= 2# Then
                msg = msg & "   |   " & Format$(cellTotalDbl, "#,##0") & " cells (" & CStr(selRCount) & "R x " & CStr(visSelCols) & "C)"
                If cellTotalDbl <= 50000# Then
                    aggRightText = BuildSelectionAggregatesText()
                End If
            End If
        End If
    Else
        Dim selCnt As Long: selCnt = Me.SelectionCount
        If selCnt > 0 Then
            msg = msg & "   |   " & Format$(selCnt, "#,##0") & IIf(selCnt = 1, " row selected", " rows selected")
        End If
    End If
    m_footerLabel.Caption = msg
    '
    If Not m_footerRightLabel Is Nothing Then
        Dim rParts(0 To 2) As String, rShort(0 To 2) As String
        Dim rCnt As Long
        If m_frozenColumns > 0 And m_hasFrozenDataCols Then
            Dim frzActual As Long, fcIdx As Long
            For fcIdx = 0 To m_colCount - 1
                If m_cols(fcIdx).Visible And m_cols(fcIdx).IsFrozen Then frzActual = frzActual + 1
            Next fcIdx
            If frzActual > 0 Then
                rParts(rCnt) = "Frozen: " & CStr(frzActual)
                rShort(rCnt) = "Frz:" & CStr(frzActual)
                rCnt = rCnt + 1
            End If
        End If
        If m_sortCount > 0 Then
            rParts(rCnt) = IIf(m_sortCount = 1, "Sorted", "Sorted (" & CStr(m_sortCount) & ")")
            rShort(rCnt) = IIf(m_sortCount = 1, "Srt", "Srt(" & CStr(m_sortCount) & ")")
            rCnt = rCnt + 1
        End If
        If HasAnyFilter() Then
            Dim fColCnt As Long, fc As Long
            For fc = 0 To m_colCount - 1
                If IsColumnFiltered(fc) Then fColCnt = fColCnt + 1
            Next fc
            rParts(rCnt) = IIf(fColCnt > 1, "Filtered (" & CStr(fColCnt) & ")", "Filtered")
            rShort(rCnt) = IIf(fColCnt > 1, "Flt(" & CStr(fColCnt) & ")", "Flt")
            rCnt = rCnt + 1
        End If
        '
        Dim stateFull As String, stateShort As String, ri As Long
        For ri = 0 To rCnt - 1
            If ri > 0 Then
                stateFull = stateFull & "   |   "
                stateShort = stateShort & " | "
            End If
            stateFull = stateFull & rParts(ri)
            stateShort = stateShort & rShort(ri)
        Next ri
        '
        Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
        Dim availRightW As Single: availRightW = 200!
        If hostInW > 40! Then
            EnsureMeasureLabel
            SyncToolbarFont m_measureLabel
            m_measureLabel.Caption = msg
            Dim msgW As Single: msgW = m_measureLabel.Width
            Dim maxLeftCap As Single
            If LenB(stateFull) = 0 And LenB(aggRightText) = 0 Then
                maxLeftCap = MaxSng(54!, hostInW - 12!)
            Else
                maxLeftCap = MaxSng(54!, hostInW * 0.54!)
            End If
            Dim leftW As Single: leftW = SnapX(ClampSng(msgW + 12!, 54!, maxLeftCap))
            availRightW = SnapX(MaxSng(12!, hostInW - leftW - 12!))
            Dim footTxtTop As Single: footTxtTop = m_footerLabel.Top
            MoveControlIfNeeded m_footerLabel, SnapX(6!), footTxtTop, leftW, 18!
            MoveControlIfNeeded m_footerRightLabel, SnapX(leftW + 6!), footTxtTop, availRightW, 18!
            '
            Dim finalRight As String
            If LenB(aggRightText) = 0 Then
                If LenB(stateFull) > 0 Then
                    m_measureLabel.Caption = stateFull
                    If m_measureLabel.Width + 4! <= availRightW Then
                        finalRight = stateFull
                    Else
                        finalRight = stateShort
                    End If
                End If
            ElseIf LenB(stateFull) = 0 Then
                finalRight = aggRightText
            Else
                Dim candFull As String: candFull = stateFull & "   |   " & aggRightText
                m_measureLabel.Caption = candFull
                If m_measureLabel.Width + 4! <= availRightW Then
                    finalRight = candFull
                Else
                    Dim candShort As String: candShort = stateShort & "   |   " & aggRightText
                    m_measureLabel.Caption = candShort
                    If m_measureLabel.Width + 4! <= availRightW Then
                        finalRight = candShort
                    Else
                        finalRight = aggRightText
                    End If
                End If
            End If
            SyncLabelFont m_measureLabel
            m_footerRightLabel.Caption = finalRight
        Else
            m_footerRightLabel.Caption = IIf(LenB(aggRightText) > 0, aggRightText, stateFull)
        End If
    End If
End Sub

Private Function IsNonBlankCellValue(ByRef rv As Variant, ByVal cType As lbColumnType) As Boolean
    Dim vt As VbVarType: vt = VarType(rv)
    If vt = vbEmpty Or vt = vbNull Then Exit Function
    If cType = lbColColorBadge Then
        Dim dummyBC As Long, dummyBH As Boolean, bTxt As String
        ParseBadgeValue rv, False, 0, dummyBC, bTxt, dummyBH
        IsNonBlankCellValue = (LenB(bTxt) > 0)
    ElseIf vt = vbString Then
        IsNonBlankCellValue = (LenB(rv) > 0)
    Else
        IsNonBlankCellValue = True
    End If
End Function

Private Function TryExtractAggregateNumber(ByRef rv As Variant, ByVal cType As lbColumnType, ByRef outNum As Double) As Boolean
    If cType <> lbColText And cType <> lbColDataBar Then Exit Function
    Dim vt As VbVarType: vt = VarType(rv)
    Select Case vt
        Case vbEmpty, vbNull, vbError, vbDate, vbBoolean, vbObject, vbDataObject
            Exit Function
        Case vbLong, vbDouble, vbSingle, vbCurrency, vbInteger, vbDecimal, vbByte, 20
            outNum = CDbl(rv)
            TryExtractAggregateNumber = True
        Case vbString
            If LenB(rv) > 0 Then
                If IsNumeric(rv) And Not (rv Like "*[DdEe]*") Then
                    On Error Resume Next
                    outNum = CDbl(rv)
                    If Err.Number = 0 Then TryExtractAggregateNumber = True Else Err.Clear
                    On Error GoTo 0
                End If
            End If
    End Select
End Function

Private Function FormatAggregateNumber(ByVal valNum As Double, ByVal fmtCol As Long) As String
    If fmtCol >= 0 And fmtCol < m_colCount Then
        Dim colFmt As String: colFmt = m_cols(fmtCol).NumberFormat
        If LenB(colFmt) > 0 Then
            On Error Resume Next
            FormatAggregateNumber = Format$(valNum, colFmt)
            If Err.Number = 0 Then
                On Error GoTo 0
                Exit Function
            End If
            Err.Clear
            On Error GoTo 0
        End If
    End If
    Dim r2 As Double: r2 = Round(valNum, 2)
    If Abs(r2 - Round(r2, 0)) < 0.000001# Then
        FormatAggregateNumber = Format$(r2, "#,##0")
    Else
        FormatAggregateNumber = Format$(r2, "#,##0.##")
    End If
End Function

Private Function BuildSelectionAggregatesText() As String
    Dim c As Long, v As Long
    Dim nonBlankCnt As Long, numCnt As Long, fmtCol As Long: fmtCol = -1
    Dim sumVal As Double, curNum As Double
    Dim rv As Variant
    '
    For c = m_selCol1 To m_selCol2
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            Dim cType As lbColumnType: cType = m_cols(c).ColType
            For v = m_selRow1 To m_selRow2
                rv = m_data(c, m_viewMap(v))
                If IsNonBlankCellValue(rv, cType) Then
                    nonBlankCnt = nonBlankCnt + 1
                    If TryExtractAggregateNumber(rv, cType, curNum) Then
                        If numCnt = 0 Then
                            fmtCol = c
                        ElseIf fmtCol >= 0 And fmtCol <> c Then
                            If m_cols(fmtCol).NumberFormat <> m_cols(c).NumberFormat Then fmtCol = -1
                        End If
                        numCnt = numCnt + 1
                        sumVal = sumVal + curNum
                    End If
                End If
            Next v
        End If
    Next c
    '
    If numCnt > 0 Then
        Dim avgVal As Double: avgVal = sumVal / CDbl(numCnt)
        BuildSelectionAggregatesText = "Avg: " & FormatAggregateNumber(avgVal, fmtCol) _
            & "   |   Count: " & Format$(nonBlankCnt, "#,##0") _
            & "   |   Sum: " & FormatAggregateNumber(sumVal, fmtCol)
    ElseIf nonBlankCnt > 0 Then
        BuildSelectionAggregatesText = "Count: " & Format$(nonBlankCnt, "#,##0")
    End If
End Function

'-------------------------------------------------------------------------------
' Built-In Toolbar Layout, Painting & Interaction
'-------------------------------------------------------------------------------
Private Sub LayoutToolbarControls(ByVal barW As Single, ByVal barH As Single)
    Dim pillH As Single: pillH = SnapY(ClampSng(m_measuredTextHeight + 7.5!, 19.5!, barH - 3!))
    Dim pillTop As Single: pillTop = SnapY((barH - pillH) / 2!)
    Dim txtTop As Single: txtTop = SnapY(pillTop + (pillH - 11.25!) / 2!)
    Dim gapX As Single: gapX = SnapX(4.5!)
    Dim curRight As Single: curRight = SnapX(barW - 5.25!)
    '
    Dim flags(0 To TOOL_PILL_COUNT - 1) As lbToolbarItems
    flags(0) = lbToolFilter
    flags(1) = lbToolFreeze
    flags(2) = lbToolAutoFit
    flags(3) = lbToolSummary
    flags(4) = lbToolZebra
    flags(5) = lbToolGridLines
    '
    Dim widths(0 To TOOL_PILL_COUNT - 1) As Single
    widths(0) = SnapX(45!)
    widths(1) = SnapX(61.5!)
    widths(2) = SnapX(48!)
    widths(3) = SnapX(43.5!)
    widths(4) = SnapX(42!)
    widths(5) = SnapX(52.5!)
    '
    Dim canShowTotals As Boolean: canShowTotals = (m_showSummaryRow Or HasAnyColumnSummary())
    Dim pillHostLeft(0 To TOOL_PILL_COUNT - 1) As Single
    Dim i As Long
    For i = TOOL_PILL_COUNT - 1 To 0 Step -1
        Dim allowPill As Boolean: allowPill = ((m_toolbarItems And flags(i)) <> 0)
        If i = 3 And Not canShowTotals Then allowPill = False
        If allowPill And curRight - widths(i) > 24! Then
            curRight = SnapX(curRight - widths(i))
            pillHostLeft(i) = curRight
            m_toolPillWidth(i) = widths(i)
            m_toolPillVis(i) = True
            curRight = SnapX(curRight - gapX)
        Else
            m_toolPillVis(i) = False
        End If
    Next i
    '
    Dim toolsLeft As Single: toolsLeft = 0!
    If (m_toolbarItems And lbToolSearch) <> 0 And curRight > 80! Then
        Dim sLeft As Single: sLeft = SnapX(5.25!)
        Dim maxSearchW As Single: maxSearchW = SnapX(curRight - sLeft - 4.5!)
        Dim sWidth As Single: sWidth = SnapX(ClampSng(barW * 0.34!, 88!, MinSng(186!, maxSearchW)))
        If sWidth > maxSearchW Then sWidth = maxSearchW
        '
        m_searchFrame.Move sLeft, pillTop, sWidth, pillH
        m_searchFrame.Visible = True
        '
        Dim inW As Single: inW = MaxSng(24!, m_searchFrame.InsideWidth)
        Dim inH As Single: inH = MaxSng(12!, m_searchFrame.InsideHeight)
        Dim lblW As Single: lblW = SnapX(31.5!)
        Dim inLblTop As Single: inLblTop = SnapY(MaxSng(1.5!, (inH - 10.5!) / 2!))
        '
        m_searchIcon.Move SnapX(3.75!), inLblTop, lblW, 12!
        m_searchIcon.Visible = True
        m_searchIconHit.Move 0!, 0!, SnapX(3.75! + lblW), inH
        m_searchIconHit.Visible = True
        m_searchIconHit.ZOrder 0
        '
        Dim clrW As Single: clrW = SnapX(13.5!)
        Dim clrLeft As Single: clrLeft = SnapX(MaxSng(3.75! + lblW + 12!, inW - clrW))
        Dim inClrTop As Single: inClrTop = SnapY(MaxSng(1.5!, (inH - 9!) / 2!))
        m_searchClearLbl.Move clrLeft, inClrTop, clrW, 10.5!
        m_searchClearLbl.ZOrder 0
        m_searchClearHit.Move clrLeft, 0!, clrW, inH
        m_searchClearHit.ZOrder 0
        '
        Dim tbLeft As Single: tbLeft = SnapX(3.75! + lblW + 1.5!)
        Dim tbWidth As Single: tbWidth = MaxSng(14!, clrLeft - tbLeft - 0.75!)
        Dim tbTop As Single: tbTop = SnapY(1.5!)
        Dim tbH As Single: tbH = MaxSng(14.25!, SnapY(inH - tbTop))
        m_searchBox.Move tbLeft, tbTop, tbWidth, tbH
        m_searchBox.Visible = True
        m_searchBox.ZOrder 0
        If m_searchClearHit.Visible Then m_searchClearHit.ZOrder 0
        '
        toolsLeft = SnapX(sLeft + sWidth + 2.25!)
    Else
        m_searchFrame.Visible = False
        SetSearchFocused False
        toolsLeft = 0!
    End If
    '
    Dim toolsW As Single: toolsW = MaxSng(4!, barW - toolsLeft)
    m_toolbarFrame.Move toolsLeft, 0!, toolsW, barH
    m_toolbarFrame.BackColor = m_footerBackColor
    m_toolbarFrame.Visible = True
    '
    Dim pillZDirty As Boolean
    For i = 0 To TOOL_PILL_COUNT - 1
        If m_toolPillVis(i) Then
            If m_toolPillBg(i) Is Nothing Then
                Set m_toolPillBg(i) = m_toolbarFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "PillBg_" & i, True)
                With m_toolPillBg(i)
                    .BackStyle = fmBackStyleOpaque
                    .BackColor = RGB(255, 255, 255)
                    .BorderStyle = fmBorderStyleSingle
                    .BorderColor = m_gridLineColor
                    .Caption = vbNullString
                End With
                Set m_toolPillTxt(i) = m_toolbarFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "PillTxt_" & i, True)
                With m_toolPillTxt(i)
                    .BackStyle = fmBackStyleTransparent
                    .BorderStyle = fmBorderStyleNone
                    .ForeColor = m_headerForeColor
                    .TextAlign = fmTextAlignCenter
                    .WordWrap = False
                    SyncToolbarFont m_toolPillTxt(i)
                End With
                pillZDirty = True
            End If
            Dim localLeft As Single: localLeft = SnapX(pillHostLeft(i) - toolsLeft)
            m_toolPillLeft(i) = localLeft
            MoveControlIfNeeded m_toolPillBg(i), localLeft, pillTop, widths(i), pillH
            If Not m_toolPillBg(i).Visible Then m_toolPillBg(i).Visible = True
            MoveControlIfNeeded m_toolPillTxt(i), localLeft, txtTop, widths(i), 18!
            If Not m_toolPillTxt(i).Visible Then m_toolPillTxt(i).Visible = True
            If pillZDirty Then m_toolPillTxt(i).ZOrder 0
        ElseIf Not m_toolPillBg(i) Is Nothing Then
            If m_toolPillBg(i).Visible Then m_toolPillBg(i).Visible = False
            If m_toolPillTxt(i).Visible Then m_toolPillTxt(i).Visible = False
        End If
    Next i
    '
    MoveControlIfNeeded m_toolbarOverlay, 0!, 0!, toolsW, barH
    If pillZDirty Then m_toolbarOverlay.ZOrder 0
End Sub

Private Sub RefreshToolbar()
    If Not m_isInitialized Or Not m_toolbarBg.Visible Then Exit Sub
    '
    If m_searchFrame.Visible Then
        Dim hasSearch As Boolean: hasSearch = (LenB(m_globalFilter) > 0)
        If m_searchClearLbl.Visible <> hasSearch Then m_searchClearLbl.Visible = hasSearch
        If m_searchClearHit.Visible <> hasSearch Then m_searchClearHit.Visible = hasSearch
        If hasSearch Then
            m_searchClearLbl.ZOrder 0
            m_searchClearHit.ZOrder 0
        ElseIf m_hoverToolIdx = TOOL_HIT_CLEAR_SEARCH Then
            m_hoverToolIdx = -1
        End If
        Dim wantSBoxBd As Long: wantSBoxBd = IIf(m_isSearchFocused, m_selectionColor, m_gridLineColor)
        If m_searchFrame.BorderColor <> wantSBoxBd Then m_searchFrame.BorderColor = wantSBoxBd
        If m_searchBox.ForeColor <> m_foreColor Then m_searchBox.ForeColor = m_foreColor
        Dim wantClrFg As Long: wantClrFg = IIf(m_hoverToolIdx = TOOL_HIT_CLEAR_SEARCH, RGB(220, 38, 38), m_footerForeColor)
        If m_searchClearLbl.ForeColor <> wantClrFg Then m_searchClearLbl.ForeColor = wantClrFg
    End If
    '
    Dim i As Long
    For i = 0 To TOOL_PILL_COUNT - 1
        If m_toolPillVis(i) Then PaintToolbarPill i
    Next i
End Sub

Private Sub PaintToolbarPill(ByVal pillIdx As Long)
    If pillIdx < 0 Or pillIdx >= TOOL_PILL_COUNT Then Exit Sub
    If Not m_toolPillVis(pillIdx) Then Exit Sub
    '
    Dim cap As String, isActive As Boolean
    Select Case pillIdx
        Case 0 ' Filter buttons toggle (Shift+Click clears all filters)
            Dim hasColFlt As Boolean: hasColFlt = HasColumnFilters()
            cap = IIf(hasColFlt, "Filter *", "Filter")
            isActive = (m_showFilters Or hasColFlt)
        Case 1 ' Freeze / Unfreeze (Excel-style: freezes columns to the left of the active column)
            Dim actFrzCnt As Long, fcIdx As Long
            For fcIdx = 0 To m_colCount - 1
                If m_cols(fcIdx).IsFrozen And m_cols(fcIdx).Visible And m_cols(fcIdx).Width > 0! Then
                    actFrzCnt = actFrzCnt + 1
                End If
            Next fcIdx
            Dim actFrz As Boolean: actFrz = (actFrzCnt > 0)
            cap = IIf(actFrz, "Unfreeze (" & CStr(actFrzCnt) & ")", "Freeze Left")
            isActive = actFrz
        Case 2 ' AutoFit
            cap = "AutoFit"
            isActive = False
        Case 3 ' Summary / Total row toggle
            cap = "Totals"
            isActive = m_showSummaryRow
        Case 4 ' Zebra alternating rows toggle
            cap = "Zebra"
            isActive = m_useAltRowColor
        Case 5 ' Grid
            Select Case m_gridLines
                Case lbGridBoth:       cap = "Grid: All": isActive = True
                Case lbGridHorizontal: cap = "Grid: H":   isActive = True
                Case lbGridVertical:   cap = "Grid: V":   isActive = True
                Case Else:             cap = "Grid: Off": isActive = False
            End Select
    End Select
    '
    Dim isHov As Boolean: isHov = (m_hoverToolIdx = pillIdx)
    Dim bgCol As Long, bdCol As Long, fgCol As Long
    If isActive Then
        bgCol = IIf(isHov, RGB(191, 219, 254), RGB(219, 234, 254))
        bdCol = RGB(59, 130, 246)
        fgCol = RGB(29, 78, 216)
    ElseIf isHov Then
        bgCol = RGB(241, 245, 249)
        bdCol = RGB(148, 163, 184)
        fgCol = m_foreColor
    Else
        bgCol = RGB(255, 255, 255)
        bdCol = RGB(203, 213, 225)
        fgCol = m_headerForeColor
    End If
    '
    If m_toolPillTxt(pillIdx).Caption <> cap Then m_toolPillTxt(pillIdx).Caption = cap
    If m_toolPillTxt(pillIdx).ForeColor <> fgCol Then m_toolPillTxt(pillIdx).ForeColor = fgCol
    If m_toolPillBg(pillIdx).BackColor <> bgCol Then m_toolPillBg(pillIdx).BackColor = bgCol
    If m_toolPillBg(pillIdx).BorderColor <> bdCol Then m_toolPillBg(pillIdx).BorderColor = bdCol
End Sub

Private Sub SetHoverToolbarItem(ByVal newIdx As Long)
    Dim prevIdx As Long: prevIdx = m_hoverToolIdx
    If prevIdx = newIdx Then Exit Sub
    m_hoverToolIdx = newIdx
    '
    If prevIdx >= 0 And prevIdx < TOOL_PILL_COUNT Then PaintToolbarPill prevIdx
    If prevIdx = TOOL_HIT_CLEAR_SEARCH And Not m_searchClearLbl Is Nothing Then
        m_searchClearLbl.ForeColor = m_footerForeColor
    End If
    '
    If newIdx >= 0 And newIdx < TOOL_PILL_COUNT Then PaintToolbarPill newIdx
    If newIdx = TOOL_HIT_CLEAR_SEARCH And Not m_searchClearLbl Is Nothing Then
        m_searchClearLbl.ForeColor = RGB(220, 38, 38)
    End If
End Sub

Private Function HitTestToolbar(ByVal barX As Single, ByVal barY As Single) As Long
    Dim i As Long
    For i = 0 To TOOL_PILL_COUNT - 1
        If m_toolPillVis(i) Then
            If barX >= m_toolPillLeft(i) And barX <= m_toolPillLeft(i) + m_toolPillWidth(i) Then
                If barY >= m_toolPillBg(i).Top And barY <= m_toolPillBg(i).Top + m_toolPillBg(i).Height Then
                    HitTestToolbar = i
                    Exit Function
                End If
            End If
        End If
    Next i
    HitTestToolbar = -1
End Function

Private Function ComputeFreezeLeftCount(ByVal refCol As Long, ByVal fallbackFirstCol As Boolean) As Long
    Dim visCols As Long, colsLeft As Long, maxFitCols As Long
    Dim maxFrzW As Single: maxFrzW = MaxSng(24!, m_hostFrame.InsideWidth - GutterWidthPt() - 54!)
    Dim accW As Single, c As Long, fitStopped As Boolean
    '
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            visCols = visCols + 1
            If Not fitStopped And (accW + m_cols(c).Width <= maxFrzW Or maxFitCols = 0) Then
                accW = SnapX(accW + m_cols(c).Width)
                maxFitCols = maxFitCols + 1
            Else
                fitStopped = True
            End If
            If refCol >= 0 And c < refCol Then
                colsLeft = colsLeft + 1
            End If
        End If
    Next c
    '
    If visCols <= 1 Then
        ComputeFreezeLeftCount = 0
        Exit Function
    End If
    '
    ' Excel-style: freeze all visible columns strictly to the left of refCol.
    Dim target As Long
    If colsLeft > 0 Then
        target = colsLeft
    ElseIf fallbackFirstCol Then
        target = 1
    Else
        ComputeFreezeLeftCount = 0
        Exit Function
    End If
    If target > visCols - 1 Then target = visCols - 1
    If maxFitCols > 0 And target > maxFitCols Then target = maxFitCols
    ComputeFreezeLeftCount = target
End Function

Private Function ComputeTargetFreezeColumns() As Long
    ComputeTargetFreezeColumns = ComputeFreezeLeftCount(m_activeCol, True)
End Function

Private Sub m_toolbarOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_enabled Then Exit Sub
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearOpenPopupHovers
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverFilterBtn -1
    SetHoverToolbarItem HitTestToolbar(X, Y)
End Sub

Private Sub m_toolbarOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_enabled Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    If Button <> 1 Then Exit Sub
    '
    Dim hitIdx As Long: hitIdx = HitTestToolbar(X, Y)
    Select Case hitIdx
        Case 0 ' Header Filter Buttons toggle (Shift+Click clears all filters)
            If ((Shift And 1) <> 0 Or IsShiftDown()) And HasAnyFilter() Then
                ClearFilters
            Else
                Me.ShowFilters = Not m_showFilters
            End If
            Me.SetFocus
        '
        Case 1 ' Excel-style Freeze / Unfreeze toggle (Shift+Click re-freezes directly at active column)
            If m_frozenColumns > 0 And (Shift And 1) = 0 And Not IsShiftDown() Then
                Me.FrozenColumns = 0
            Else
                Me.FrozenColumns = ComputeTargetFreezeColumns()
            End If
            Me.SetFocus
        '
        Case 2 ' AutoFit All Columns
            Me.AutoFitColumns
            Me.SetFocus
        '
        Case 3 ' Summary / Total row toggle
            Me.ShowSummaryRow = Not m_showSummaryRow
            Me.SetFocus
        '
        Case 4 ' Zebra alternating rows toggle
            m_useAltRowColor = Not m_useAltRowColor
            InvalidatePoolBindings
            RequestRefresh DataChanged:=False, LayoutChanged:=False
            Me.SetFocus
        '
        Case 5 ' GridLines cycle
            Select Case m_gridLines
                Case lbGridBoth:       Me.GridLines = lbGridHorizontal
                Case lbGridHorizontal: Me.GridLines = lbGridVertical
                Case lbGridVertical:   Me.GridLines = lbGridNone
                Case Else:             Me.GridLines = lbGridBoth
            End Select
            Me.SetFocus
        '
        Case Else
            Me.SetFocus
    End Select
End Sub

Private Sub SetSearchFocused(ByVal focused As Boolean)
    m_isSearchFocused = focused
    If Not m_searchFrame Is Nothing Then
        Dim wantBd As Long: wantBd = IIf(focused, m_selectionColor, m_gridLineColor)
        If m_searchFrame.BorderColor <> wantBd Then m_searchFrame.BorderColor = wantBd
    End If
End Sub

Private Sub SyncSearchFocusState()
    If Not m_isInitialized Or m_searchFrame Is Nothing Then Exit Sub
    If Not m_searchFrame.Visible Then
        If m_isSearchFocused Then SetSearchFocused False
        Exit Sub
    End If
    On Error GoTo FocusSyncDone
    If Not (m_hostFrame.Parent.ActiveControl Is m_hostFrame) Then
        If m_isSearchFocused Then SetSearchFocused False
        Exit Sub
    End If
    Dim isSearchAct As Boolean: isSearchAct = (m_hostFrame.ActiveControl Is m_searchFrame)
    If isSearchAct <> m_isSearchFocused Then SetSearchFocused isSearchAct
FocusSyncDone:
    Err.Clear
End Sub

Private Sub SyncSearchBoxText()
    If m_searchBox Is Nothing Then Exit Sub
    If m_searchBox.Value <> m_globalFilter Then
        m_suppressSearchEvent = True
        m_searchBox.Value = m_globalFilter
        m_suppressSearchEvent = False
    End If
End Sub

Private Sub m_searchFrame_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_enabled Or Button <> 1 Then Exit Sub
    FocusSearch
End Sub

Private Sub m_searchFrame_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverToolbarItem -1
    SetHoverFilterBtn -1
End Sub

Private Sub m_searchIconHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_enabled Or Button <> 1 Then Exit Sub
    FocusSearch
End Sub

Private Sub m_searchIconHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverToolbarItem -1
    SetHoverFilterBtn -1
End Sub

Private Sub m_searchClearHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_enabled Or Button <> 1 Then Exit Sub
    Me.GlobalFilter = vbNullString
    FocusSearch
End Sub

Private Sub m_searchClearHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_enabled Then Exit Sub
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverFilterBtn -1
    SetHoverToolbarItem TOOL_HIT_CLEAR_SEARCH
End Sub

Private Sub m_searchBox_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    SetSearchFocused True
End Sub

Private Sub m_searchBox_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverToolbarItem -1
    SetHoverFilterBtn -1
End Sub

Private Sub m_searchBox_Change()
    If m_suppressSearchEvent Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    SetSearchFocused True
    If m_globalFilter <> m_searchBox.Value Then
        Dim activeSrc As Long: activeSrc = ActiveSourceRow()
        m_globalFilter = m_searchBox.Value
        m_topViewRow = 0
        SetScrollVertical 0!
        RebuildProjection
        If activeSrc >= 0 Then ApplyRestoredActiveSrcInMemory activeSrc
        UpdateBodyScrollBars
        SyncPaneScrollGeometry
        RefreshToolbar
        RefreshHeadersAndFilters
        RefreshViewport True
        RefreshSummaryRow
        RefreshFooter
        RaiseEvent FilterChanged(m_viewCount, m_totalRows)
    End If
End Sub

Private Sub m_searchBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    SetSearchFocused True
    Select Case KeyCode.Value
        Case vbKeyEscape
            If LenB(m_searchBox.Value) > 0 Then
                m_searchBox.Value = vbNullString
            Else
                Me.SetFocus
            End If
            KeyCode.Value = 0
        '
        Case vbKeyReturn, vbKeyDown
            If m_viewCount > 0 And m_activeViewRow < 0 Then
                Dim firstVisC As Long: firstVisC = FirstVisibleColumn()
                If firstVisC >= 0 Then
                    ProcessCellSelection 0, firstVisC, False
                Else
                    ProcessRowSelection 0, False, 0
                End If
            End If
            Me.SetFocus
            KeyCode.Value = 0
    End Select
End Sub

Private Sub m_searchBox_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    SyncSearchFocusState
End Sub

Private Sub RefreshViewport(ByVal forceRepaintAll As Boolean)
    If Not m_isInitialized Then Exit Sub
    '
    If forceRepaintAll Then
        m_anchorBgValid = False
        If m_layoutSyncedBounds Then
            m_layoutSyncedBounds = False
        Else
            SyncOverlayBounds
        End If
    End If
    Dim bodyInH As Single: bodyInH = m_bodyInH
    Dim bodyInW As Single: bodyInW = m_bodyInW
    Dim k As Long
    '
    If m_viewCount = 0 Then
        HideAllPoolRows
        HideAllBodyOverlays
        For k = 0 To m_frzVertGridCount - 1
            If Not m_frzVertGridLines(k) Is Nothing Then
                If m_frzVertGridLines(k).Visible Then m_frzVertGridLines(k).Visible = False
            End If
        Next k
        For k = 0 To m_vertGridCount - 1
            If Not m_vertGridLines(k) Is Nothing Then
                If m_vertGridLines(k).Visible Then m_vertGridLines(k).Visible = False
            End If
        Next k
        With m_emptyLabel
            .Left = m_bodyFrame.ScrollLeft
            .Top = SnapY(m_bodyFrame.ScrollTop + MaxSng(4!, (bodyInH - m_measuredTextHeight) / 2!))
            .Width = MaxSng(20!, bodyInW)
            .Height = MaxSng(36!, m_cellLabelHeightPt)
            .Caption = IIf(m_totalRows > 0 And HasAnyFilter(), "No matching items", m_emptyText)
            .Visible = True
        End With
        If m_bodyZOrderDirty Then RebuildBodyZOrderStack
        Exit Sub
    Else
        If m_emptyLabel.Visible Then m_emptyLabel.Visible = False
        If (m_gridLines And lbGridVertical) <> 0 Then
            For k = 0 To m_frzVertGridCount - 1
                If Not m_frzVertGridLines(k) Is Nothing Then
                    If Not m_frzVertGridLines(k).Visible Then m_frzVertGridLines(k).Visible = True
                End If
            Next k
            For k = 0 To m_vertGridCount - 1
                If Not m_vertGridLines(k) Is Nothing Then
                    If Not m_vertGridLines(k).Visible Then m_vertGridLines(k).Visible = True
                End If
            Next k
        End If
    End If
    '
    Dim revNew As Boolean: revNew = RevealVisibleColumns(m_bodyFrame.ScrollLeft, bodyInW)
    Dim wantPool As Long: wantPool = PoolTargetSlots(bodyInH)
    If revNew Or wantPool > m_poolCount Then
        EnsurePoolCapacity MaxLng(m_poolCount, wantPool)
        If revNew Then InvalidatePoolBindings
    End If
    If m_poolCount <= 0 Then Exit Sub
    '
    Dim firstRow As Long, visSlots As Long
    visSlots = Int(bodyInH / m_rowHeight) + 2
    If visSlots > m_poolCount Then visSlots = m_poolCount
    '
    If Not m_scaledScrollMode Then
        firstRow = Int(m_bodyFrame.ScrollTop / m_rowHeight)
        If firstRow < 0 Then firstRow = 0
        m_topViewRow = firstRow
    Else
        Dim maxScroll As Single: maxScroll = MaxSng(1!, m_bodyFrame.ScrollHeight - bodyInH)
        Dim maxTopRow As Long: maxTopRow = m_viewCount - MaxLng(1, Int(bodyInH / m_rowHeight))
        If maxTopRow < 0 Then maxTopRow = 0
        firstRow = CLng(Round((m_bodyFrame.ScrollTop / maxScroll) * CDbl(maxTopRow), 0))
        If firstRow < 0 Then firstRow = 0
        If firstRow > maxTopRow Then firstRow = maxTopRow
        m_topViewRow = firstRow
    End If
    '
    Dim lastRow As Long: lastRow = firstRow + visSlots - 1
    If lastRow >= m_viewCount Then lastRow = m_viewCount - 1
    '
    m_renderStamp = m_renderStamp + 1
    If m_renderStamp > 2000000000 Then
        Erase m_usedSlotStamp
        m_usedSlotStampCap = 0
        m_renderStamp = 1
    End If
    If m_poolCount > m_usedSlotStampCap Then
        ReDim m_usedSlotStamp(0 To m_poolCount - 1)
        m_usedSlotStampCap = m_poolCount
    End If
    '
    Dim vRow As Long, slotIdx As Long, targetTop As Single
    Dim snappedScrollTop As Single: snappedScrollTop = SnapY(m_bodyFrame.ScrollTop)
    '
    For vRow = firstRow To lastRow
        ' Bijective ring-buffer slot mapping in BOTH Tier 1 & Tier 2 (visSlots <= m_poolCount)!
        slotIdx = vRow Mod m_poolCount
        If Not m_scaledScrollMode Then
            targetTop = SnapY(CSng(vRow) * m_rowHeight)
        Else
            targetTop = SnapY(snappedScrollTop + CSng(vRow - firstRow) * m_rowHeight)
        End If
        '
        m_usedSlotStamp(slotIdx) = m_renderStamp
        RenderRowSlot slotIdx, vRow, targetTop, forceRepaintAll
    Next vRow
    '
    Dim s As Long
    For s = 0 To m_poolCount - 1
        If m_usedSlotStamp(s) <> m_renderStamp Then
            If m_pool(s).HasVisibleControls Then HidePoolSlot s
        End If
    Next s
    '
    m_renderedFirstRow = firstRow
    m_renderedLastRow = lastRow
    m_renderedTier2Top = snappedScrollTop
    m_renderedScrollBandW = m_scrollColsWidthPt
    '
    UpdateViewportOverlays firstRow, lastRow, snappedScrollTop
    If m_bodyZOrderDirty Then RebuildBodyZOrderStack
    If m_inputState.Active And Not m_inputBox Is Nothing Then m_inputBox.ZOrder 0
End Sub

Private Sub ResetSingleRectCache(ByRef c As PoolRectCache, ByVal resetVis As Boolean)
    c.WidthPt = -1!
    If resetVis Then c.Visible = False
End Sub

Private Sub ResetOverlayRectCaches(Optional ByVal resetVis As Boolean = True)
    ResetSingleRectCache m_gutterRightCache, resetVis
    ResetSingleRectCache m_gutterBaseCache, resetVis
    ResetSingleRectCache m_gutterHoverCache, resetVis
    ResetSingleRectCache m_gutterSpanCache, resetVis
    ResetSingleRectCache m_frzHoverCache, resetVis
    ResetSingleRectCache m_hoverCache, resetVis
    ResetSingleRectCache m_frzSelRangeCache, resetVis
    ResetSingleRectCache m_selRangeCache, resetVis
    ResetSingleRectCache m_frzActCellBgCache, resetVis
    ResetSingleRectCache m_actCellBgCache, resetVis
    ResetSingleRectCache m_frzBotGridCache, resetVis
    ResetSingleRectCache m_botGridCache, resetVis
    ResetSingleRectCache m_rightMaskCache, resetVis
    ResetSingleRectCache m_frzActRowCache, resetVis
    ResetSingleRectCache m_actRowCache, resetVis
    ResetSingleRectCache m_frzActBoxCache, resetVis
    ResetSingleRectCache m_actBoxCache, resetVis
End Sub

Private Sub HideAllBodyOverlays()
    HideRectLabelCached m_gutterRightLine, m_gutterRightCache
    HideRectLabelCached m_gutterBaseBg, m_gutterBaseCache
    HideRectLabelCached m_gutterHoverBox, m_gutterHoverCache
    HideRectLabelCached m_gutterSpanBox, m_gutterSpanCache
    HideRectLabelCached m_frozenHoverBand, m_frzHoverCache
    HideRectLabelCached m_hoverBand, m_hoverCache
    HideRectLabelCached m_frozenSelRangeBox, m_frzSelRangeCache
    HideRectLabelCached m_selRangeBox, m_selRangeCache
    HideRectLabelCached m_frozenActCellBg, m_frzActCellBgCache
    HideRectLabelCached m_actCellBg, m_actCellBgCache
    HideRectLabelCached m_frozenBottomGridLine, m_frzBotGridCache
    HideRectLabelCached m_bottomGridLine, m_botGridCache
    HideRectLabelCached m_rightMaskStrip, m_rightMaskCache
    HideRectLabelCached m_frozenActRowBox, m_frzActRowCache
    HideRectLabelCached m_actRowBox, m_actRowCache
    HideActiveCellOutlines
End Sub

Private Function RowTopInViewport(ByVal vRow As Long, ByVal firstRow As Long, ByVal snappedScrollTop As Single) As Single
    If Not m_scaledScrollMode Then
        RowTopInViewport = SnapY(CSng(vRow) * m_rowHeight)
    Else
        RowTopInViewport = SnapY(snappedScrollTop + CSng(vRow - firstRow) * m_rowHeight)
    End If
End Function

Private Function ResolveAnchorCellBg(ByVal srcRow As Long, ByVal vRow As Long, ByVal colIdx As Long) As Long
    If m_anchorBgValid Then
        If m_anchorBgSrcRow = srcRow And m_anchorBgViewRow = vRow And m_anchorBgCol = colIdx Then
            ResolveAnchorCellBg = m_anchorBgColor
            Exit Function
        End If
    End If
    '
    Dim rowBg As Long, hasCustom As Boolean
    rowBg = IIf(m_useAltRowColor And ((vRow And 1) = 1), m_altRowColor, m_backColor)
    If m_hasRowStyles Then
        If m_rowStyles(srcRow).HasBackColor Then
            rowBg = m_rowStyles(srcRow).BackColor
            hasCustom = (rowBg <> m_backColor)
        End If
    End If
    '
    Dim cellBg As Long: cellBg = rowBg
    If m_cellStyleCount > 0 Then
        If m_rowStyles(srcRow).HasCellOverrides Then
            Dim ovrIdx As Long: ovrIdx = FindCellStyleIndex(srcRow, colIdx)
            If ovrIdx >= 0 Then
                If m_cellStyles(ovrIdx).Style.HasBackColor Then
                    cellBg = m_cellStyles(ovrIdx).Style.BackColor
                    hasCustom = True
                End If
            End If
        End If
    End If
    '
    Dim evtBg As Long: evtBg = cellBg
    Dim evtFg As Long: evtFg = m_foreColor
    Dim evtBold As Boolean: evtBold = m_fontBold
    RaiseEvent FormatCell(srcRow, colIdx, m_data(colIdx, srcRow), evtBg, evtFg, evtBold)
    If evtBg <> cellBg Then
        cellBg = evtBg
        hasCustom = True
    End If
    '
    Dim resBg As Long: resBg = IIf(hasCustom, cellBg, m_backColor)
    m_anchorBgValid = True
    m_anchorBgSrcRow = srcRow
    m_anchorBgViewRow = vRow
    m_anchorBgCol = colIdx
    m_anchorBgColor = resBg
    ResolveAnchorCellBg = resBg
End Function

Private Sub UpdateGutterHoverOverlay(ByVal firstRow As Long, ByVal lastRow As Long, ByVal snappedScrollTop As Single)
    If m_gutterWidthPt <= 0! Or Not m_hasLeftBodyPane Or m_viewCount <= 0 Or firstRow < 0 Then
        HideRectLabelCached m_gutterHoverBox, m_gutterHoverCache
        Exit Sub
    End If
    '
    Dim gRow As Long: gRow = m_hoverGutterRow
    If gRow >= firstRow And gRow <= lastRow And gRow < m_viewCount Then
        If Not m_selected(m_viewMap(gRow)) Then
            Dim inSpan As Boolean
            inSpan = (m_hasCellSelection And gRow >= m_selRow1 And gRow <= m_selRow2) Or (gRow = m_activeViewRow)
            If Not inSpan Then
                ApplyRectLabelCached m_gutterHoverBox, m_gutterHoverCache _
                    , 0!, RowTopInViewport(gRow, firstRow, snappedScrollTop) _
                    , m_gutterWidthPt, m_rowHeight, RGB(226, 232, 240), fmBorderStyleNone, 0
                Exit Sub
            End If
        End If
    End If
    HideRectLabelCached m_gutterHoverBox, m_gutterHoverCache
End Sub

Private Sub UpdateHoverOverlay(ByVal firstRow As Long, ByVal lastRow As Long, ByVal snappedScrollTop As Single)
    If Not m_useHoverColor Or m_viewCount <= 0 Or firstRow < 0 Then
        HideRectLabelCached m_frozenHoverBand, m_frzHoverCache
        HideRectLabelCached m_hoverBand, m_hoverCache
        Exit Sub
    End If
    '
    Dim hRow As Long: hRow = m_hoverViewRow
    If hRow >= firstRow And hRow <= lastRow And hRow < m_viewCount Then
        If Not m_selected(m_viewMap(hRow)) Then
            Dim hovTop As Single: hovTop = RowTopInViewport(hRow, firstRow, snappedScrollTop)
            Dim dataFrzW As Single: dataFrzW = MaxSng(0!, m_frozenWidthPt - m_gutterWidthPt)
            If dataFrzW > 0.05! And m_hasLeftBodyPane Then
                ApplyRectLabelCached m_frozenHoverBand, m_frzHoverCache _
                    , m_gutterWidthPt, hovTop, dataFrzW, m_rowHeight, m_hoverColor, fmBorderStyleNone, 0
            Else
                HideRectLabelCached m_frozenHoverBand, m_frzHoverCache
            End If
            If m_scrollColsWidthPt > 0.05! Then
                ApplyRectLabelCached m_hoverBand, m_hoverCache _
                    , 0!, hovTop, m_scrollColsWidthPt, m_rowHeight, m_hoverColor, fmBorderStyleNone, 0
            Else
                HideRectLabelCached m_hoverBand, m_hoverCache
            End If
            Exit Sub
        End If
    End If
    HideRectLabelCached m_frozenHoverBand, m_frzHoverCache
    HideRectLabelCached m_hoverBand, m_hoverCache
End Sub

Private Sub UpdateViewportOverlays(ByVal firstRow As Long, ByVal lastRow As Long, ByVal snappedScrollTop As Single)
    If m_viewCount <= 0 Or firstRow < 0 Or lastRow < firstRow Then
        HideAllBodyOverlays
        Exit Sub
    End If
    '
    Dim gutterW As Single: gutterW = m_gutterWidthPt
    Dim dataFrzW As Single: dataFrzW = MaxSng(0!, m_frozenWidthPt - gutterW)
    Dim showHGrid As Boolean: showHGrid = ((m_gridLines And lbGridHorizontal) <> 0)
    '
    ' 1. Global gutter base, right divider, active/selection span, and hover cell
    If gutterW > 0! And m_hasLeftBodyPane Then
        Dim gutBaseH As Single
        If m_scaledScrollMode Then
            If lastRow = m_viewCount - 1 Then
                gutBaseH = SnapY(RowTopInViewport(m_viewCount - 1, firstRow, snappedScrollTop) + m_rowHeight)
            Else
                gutBaseH = m_canvasHeightPt
            End If
        Else
            gutBaseH = SnapY(CSng(m_viewCount) * m_rowHeight)
        End If
        ApplyRectLabelCached m_gutterBaseBg, m_gutterBaseCache _
            , 0!, 0!, gutterW, gutBaseH, m_headerBackColor, fmBorderStyleNone, 0
        ApplyRectLabelCached m_gutterRightLine, m_gutterRightCache _
            , SnapX(gutterW - m_linePtX), 0!, m_linePtX, gutBaseH, m_gridLineColor, fmBorderStyleNone, 0
        '
        Dim spanR1 As Long: spanR1 = 1
        Dim spanR2 As Long: spanR2 = 0
        If m_hasCellSelection Then
            spanR1 = MaxLng(firstRow, m_selRow1)
            spanR2 = MinLng(lastRow, m_selRow2)
        ElseIf m_activeViewRow >= firstRow And m_activeViewRow <= lastRow Then
            If Not m_selected(m_viewMap(m_activeViewRow)) Then
                spanR1 = m_activeViewRow
                spanR2 = m_activeViewRow
            End If
        End If
        If spanR1 <= spanR2 Then
            ApplyRectLabelCached m_gutterSpanBox, m_gutterSpanCache _
                , 0!, RowTopInViewport(spanR1, firstRow, snappedScrollTop), gutterW _
                , SnapY(CSng(spanR2 - spanR1 + 1) * m_rowHeight) _
                , BlendColor(m_headerBackColor, m_selectionColor, 0.22!), fmBorderStyleNone, 0
        Else
            HideRectLabelCached m_gutterSpanBox, m_gutterSpanCache
        End If
    Else
        HideRectLabelCached m_gutterRightLine, m_gutterRightCache
        HideRectLabelCached m_gutterBaseBg, m_gutterBaseCache
        HideRectLabelCached m_gutterSpanBox, m_gutterSpanCache
    End If
    UpdateGutterHoverOverlay firstRow, lastRow, snappedScrollTop
    '
    ' 2. Global hover row band
    UpdateHoverOverlay firstRow, lastRow, snappedScrollTop
    '
    ' 3. Global 2D cell-range selection tint & Excel anchor cell background
    Dim isMultiCellRange As Boolean
    isMultiCellRange = (m_hasCellSelection And (m_selRow1 < m_selRow2 Or m_selCol1 < m_selCol2))
    If isMultiCellRange Then
        Dim visSelR1 As Long: visSelR1 = MaxLng(firstRow, m_selRow1)
        Dim visSelR2 As Long: visSelR2 = MinLng(lastRow, m_selRow2)
        If visSelR1 <= visSelR2 And m_colCount > 0 Then
            Dim c As Long
            Dim c1 As Long: c1 = ClampLng(m_selCol1, 0, m_colCount - 1)
            Dim c2 As Long: c2 = ClampLng(m_selCol2, 0, m_colCount - 1)
            Dim hasFrzSel As Boolean, frzSelL As Single, frzSelR As Single
            Dim hasScrSel As Boolean, scrSelL As Single, scrSelR As Single
            For c = c1 To c2
                If m_cols(c).Visible And m_cols(c).Width > 0! Then
                    If m_cols(c).IsFrozen Then
                        If Not hasFrzSel Then
                            frzSelL = m_cols(c).Left
                            hasFrzSel = True
                        End If
                        frzSelR = m_cols(c).Left + m_cols(c).Width
                    Else
                        If Not hasScrSel Then
                            scrSelL = m_cols(c).Left
                            hasScrSel = True
                        End If
                        scrSelR = m_cols(c).Left + m_cols(c).Width
                    End If
                End If
            Next c
            '
            Dim selTop As Single: selTop = RowTopInViewport(visSelR1, firstRow, snappedScrollTop)
            Dim selH As Single: selH = SnapY(CSng(visSelR2 - visSelR1 + 1) * m_rowHeight)
            Dim selTint As Long: selTint = BlendColor(m_backColor, m_selectionColor, 0.18!)
            '
            If hasFrzSel And m_hasLeftBodyPane Then
                ApplyRectLabelCached m_frozenSelRangeBox, m_frzSelRangeCache _
                    , frzSelL, selTop, SnapX(frzSelR - frzSelL), selH, selTint, fmBorderStyleNone, 0
            Else
                HideRectLabelCached m_frozenSelRangeBox, m_frzSelRangeCache
            End If
            If hasScrSel Then
                ApplyRectLabelCached m_selRangeBox, m_selRangeCache _
                    , scrSelL, selTop, SnapX(scrSelR - scrSelL), selH, selTint, fmBorderStyleNone, 0
            Else
                HideRectLabelCached m_selRangeBox, m_selRangeCache
            End If
            '
            Dim showActBg As Boolean
            If m_activeViewRow >= visSelR1 And m_activeViewRow <= visSelR2 Then
                If m_activeCol >= c1 And m_activeCol <= c2 Then
                    showActBg = (m_cols(m_activeCol).Visible And m_cols(m_activeCol).Width > 0!)
                End If
            End If
            If showActBg Then
                Dim actBgTop As Single: actBgTop = RowTopInViewport(m_activeViewRow, firstRow, snappedScrollTop)
                Dim actBgCol As Long: actBgCol = ResolveAnchorCellBg(m_viewMap(m_activeViewRow), m_activeViewRow, m_activeCol)
                If m_cols(m_activeCol).IsFrozen And m_hasLeftBodyPane Then
                    HideRectLabelCached m_actCellBg, m_actCellBgCache
                    ApplyRectLabelCached m_frozenActCellBg, m_frzActCellBgCache _
                        , m_cols(m_activeCol).Left, actBgTop, m_cols(m_activeCol).Width, m_rowHeight, actBgCol, fmBorderStyleNone, 0
                Else
                    HideRectLabelCached m_frozenActCellBg, m_frzActCellBgCache
                    ApplyRectLabelCached m_actCellBg, m_actCellBgCache _
                        , m_cols(m_activeCol).Left, actBgTop, m_cols(m_activeCol).Width, m_rowHeight, actBgCol, fmBorderStyleNone, 0
                End If
            Else
                HideRectLabelCached m_frozenActCellBg, m_frzActCellBgCache
                HideRectLabelCached m_actCellBg, m_actCellBgCache
            End If
        Else
            HideRectLabelCached m_frozenSelRangeBox, m_frzSelRangeCache
            HideRectLabelCached m_selRangeBox, m_selRangeCache
            HideRectLabelCached m_frozenActCellBg, m_frzActCellBgCache
            HideRectLabelCached m_actCellBg, m_actCellBgCache
        End If
    Else
        HideRectLabelCached m_frozenSelRangeBox, m_frzSelRangeCache
        HideRectLabelCached m_selRangeBox, m_selRangeCache
        HideRectLabelCached m_frozenActCellBg, m_frzActCellBgCache
        HideRectLabelCached m_actCellBg, m_actCellBgCache
    End If
    '
    ' 4. Odd-viewCount bottom horizontal gridline cap + narrow-columns right border mask
    If showHGrid And ((m_viewCount And 1) = 1) And lastRow = m_viewCount - 1 Then
        Dim botTop As Single: botTop = SnapY(RowTopInViewport(m_viewCount - 1, firstRow, snappedScrollTop) + m_horzLineOffsetY)
        If m_frozenWidthPt > 0.05! And m_hasLeftBodyPane Then
            ApplyRectLabelCached m_frozenBottomGridLine, m_frzBotGridCache _
                , 0!, botTop, m_frozenWidthPt, m_linePtY, m_gridLineColor, fmBorderStyleNone, 0
        Else
            HideRectLabelCached m_frozenBottomGridLine, m_frzBotGridCache
        End If
        If m_scrollColsWidthPt > 0.05! Then
            ApplyRectLabelCached m_bottomGridLine, m_botGridCache _
                , 0!, botTop, m_scrollColsWidthPt, m_linePtY, m_gridLineColor, fmBorderStyleNone, 0
        Else
            HideRectLabelCached m_bottomGridLine, m_botGridCache
        End If
    Else
        HideRectLabelCached m_frozenBottomGridLine, m_frzBotGridCache
        HideRectLabelCached m_bottomGridLine, m_botGridCache
    End If
    '
    If showHGrid And m_scrollColsWidthPt > 0.05! And m_scrollColsWidthPt < m_bodyInW Then
        Dim rMaskW As Single
        rMaskW = MinSng(SnapX(m_linePtX * 2!), MaxSng(m_linePtX, m_bodyInW - m_scrollColsWidthPt))
        ApplyRectLabelCached m_rightMaskStrip, m_rightMaskCache _
            , m_scrollColsWidthPt, 0!, rMaskW, m_canvasHeightPt, m_backColor, fmBorderStyleNone, 0
    Else
        HideRectLabelCached m_rightMaskStrip, m_rightMaskCache
    End If
    '
    ' 5. Global active-row hollow outline
    Dim showActRow As Boolean
    showActRow = (m_multiSelect <> fmMultiSelectSingle And Not m_hasCellSelection _
                  And m_activeViewRow >= firstRow And m_activeViewRow <= lastRow)
    If showActRow Then
        If m_selected(m_viewMap(m_activeViewRow)) Then showActRow = False
    End If
    If showActRow Then
        Dim actRowTop As Single: actRowTop = RowTopInViewport(m_activeViewRow, firstRow, snappedScrollTop)
        If dataFrzW > 0.05! And m_hasLeftBodyPane Then
            ApplyHollowBoxCached m_frozenActRowBox, m_frzActRowCache _
                , gutterW, actRowTop, dataFrzW, m_rowHeight, m_selectionColor
        Else
            HideRectLabelCached m_frozenActRowBox, m_frzActRowCache
        End If
        If m_scrollColsWidthPt > 0.05! Then
            ApplyHollowBoxCached m_actRowBox, m_actRowCache _
                , 0!, actRowTop, m_scrollColsWidthPt, m_rowHeight, m_selectionColor
        Else
            HideRectLabelCached m_actRowBox, m_actRowCache
        End If
    Else
        HideRectLabelCached m_frozenActRowBox, m_frzActRowCache
        HideRectLabelCached m_actRowBox, m_actRowCache
    End If
    '
    ' 6. Global active-cell hollow outline
    UpdateActiveCellOutline firstRow, lastRow, snappedScrollTop
End Sub

Private Sub HideActiveCellOutlines()
    If m_frzActBoxCache.Visible Then
        m_frozenActiveCellBox.Visible = False
        m_frzActBoxCache.Visible = False
    End If
    If m_actBoxCache.Visible Then
        m_activeCellBox.Visible = False
        m_actBoxCache.Visible = False
    End If
End Sub

Private Sub ApplyHollowBoxCached(ByVal boxLbl As MSForms.Label _
                               , ByRef cache As PoolRectCache _
                               , ByVal leftPt As Single _
                               , ByVal topPt As Single _
                               , ByVal widthPt As Single _
                               , ByVal heightPt As Single _
                               , ByVal bdColor As Long)
    With cache
        If .WidthPt < 0! Then
            boxLbl.Move leftPt, topPt, widthPt, heightPt
            boxLbl.BorderColor = bdColor
            boxLbl.Visible = True
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = heightPt
            .BorderColor = bdColor: .Visible = True
            Exit Sub
        End If
        If Abs(.LeftPt - leftPt) > 0.05! Or Abs(.WidthPt - widthPt) > 0.05! Or Abs(.HeightPt - heightPt) > 0.05! Then
            boxLbl.Move leftPt, topPt, widthPt, heightPt
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = heightPt
        ElseIf Abs(.TopPt - topPt) > 0.05! Then
            boxLbl.Top = topPt
            .TopPt = topPt
        End If
        If .BorderColor <> bdColor Then
            boxLbl.BorderColor = bdColor
            .BorderColor = bdColor
        End If
        If Not .Visible Then
            boxLbl.Visible = True
            .Visible = True
        End If
    End With
End Sub

Private Sub UpdateActiveCellOutline(ByVal firstRow As Long _
                                  , ByVal lastRow As Long _
                                  , ByVal effectiveScrollTop As Single)
    If m_frozenActiveCellBox Is Nothing Or m_activeCellBox Is Nothing Then Exit Sub
    '
    If m_viewCount <= 0 Or m_activeViewRow < firstRow Or m_activeViewRow > lastRow Then
        HideActiveCellOutlines
        Exit Sub
    End If
    If m_activeCol < 0 Or m_activeCol >= m_colCount Then
        HideActiveCellOutlines
        Exit Sub
    End If
    If Not m_cols(m_activeCol).Visible Or m_cols(m_activeCol).Width <= 0! Then
        HideActiveCellOutlines
        Exit Sub
    End If
    If m_inputState.Active Then
        HideActiveCellOutlines
        Exit Sub
    End If
    '
    Dim cellTop As Single
    If Not m_scaledScrollMode Then
        cellTop = SnapY(CSng(m_activeViewRow) * m_rowHeight)
    Else
        cellTop = SnapY(effectiveScrollTop + CSng(m_activeViewRow - firstRow) * m_rowHeight)
    End If
    '
    Dim srcRow As Long: srcRow = m_viewMap(m_activeViewRow)
    Dim outlineCol As Long
    If m_selected(srcRow) Then
        outlineCol = m_selectionForeColor
    Else
        outlineCol = m_selectionColor
    End If
    '
    If m_cols(m_activeCol).IsFrozen And m_hasLeftBodyPane Then
        If m_actBoxCache.Visible Then
            m_activeCellBox.Visible = False
            m_actBoxCache.Visible = False
        End If
        ApplyHollowBoxCached m_frozenActiveCellBox, m_frzActBoxCache _
            , m_cols(m_activeCol).Left, cellTop, m_cols(m_activeCol).Width, m_rowHeight, outlineCol
    Else
        If m_frzActBoxCache.Visible Then
            m_frozenActiveCellBox.Visible = False
            m_frzActBoxCache.Visible = False
        End If
        ApplyHollowBoxCached m_activeCellBox, m_actBoxCache _
            , m_cols(m_activeCol).Left, cellTop, m_cols(m_activeCol).Width, m_rowHeight, outlineCol
    End If
End Sub

Private Sub RenderRowSlot(ByVal slotIdx As Long _
                        , ByVal vRow As Long _
                        , ByVal rowTop As Single _
                        , ByVal forceRepaint As Boolean)
    Dim srcRow As Long: srcRow = m_viewMap(vRow)
    Dim isSel As Boolean: isSel = m_selected(srcRow)
    '
    ' Ultra-fast ring-buffer skip / vertical-only shift for surviving rows during scrolling, hover & 2D drags!
    If Not forceRepaint Then
        With m_pool(slotIdx)
            If .BoundViewRow = vRow _
                And .BoundSrcRow = srcRow _
                And .BoundSelected = isSel _
                And Abs(.ScrollBandW - m_scrollColsWidthPt) < 0.1! _
                And Abs(.FrzWidthPt - m_frozenWidthPt) < 0.1! Then
                If Abs(.TopPt - rowTop) < 0.05! Then Exit Sub
                ShiftPoolSlotVertical slotIdx, rowTop
                Exit Sub
            End If
        End With
    End If
    '
    ' Compute row base background & foreground
    Dim isOddRow As Boolean: isOddRow = ((vRow And 1) = 1)
    Dim rowBg As Long, rowFg As Long, rowBold As Boolean, rowItalic As Boolean
    Dim hasCustomRowBg As Boolean
    rowBg = IIf(m_useAltRowColor And isOddRow, m_altRowColor, m_backColor)
    rowFg = m_foreColor
    rowBold = m_fontBold
    rowItalic = m_fontItalic
    '
    If m_hasRowStyles Then
        With m_rowStyles(srcRow)
            If .HasBackColor Then
                rowBg = .BackColor
                hasCustomRowBg = (rowBg <> m_backColor)
            End If
            If .HasForeColor Then rowFg = .ForeColor
            If .HasBold Then rowBold = .Bold
            If .HasItalic Then rowItalic = .Italic
        End With
    End If
    '
    ' Lazy row background bands (only allocated when row bg differs from Frame.BackColor!)
    Dim needBandColor As Boolean
    needBandColor = (isSel Or hasCustomRowBg Or (m_useAltRowColor And isOddRow And rowBg <> m_backColor))
    Dim bandBg As Long: bandBg = IIf(isSel, m_selectionColor, rowBg)
    Dim gutterW As Single: gutterW = m_gutterWidthPt
    Dim frzBandLeft As Single: frzBandLeft = IIf(isSel, 0!, gutterW)
    Dim frzBandW As Single: frzBandW = IIf(isSel, m_frozenWidthPt, MaxSng(0!, m_frozenWidthPt - gutterW))
    '
    If needBandColor And frzBandW > 0.05! And m_hasLeftBodyPane Then
        If m_pool(slotIdx).FrozenRowBand Is Nothing Then
            Set m_pool(slotIdx).FrozenRowBand = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FRow_" & slotIdx, False)
            InitSolidLine m_pool(slotIdx).FrozenRowBand, bandBg
            m_pool(slotIdx).FrzBandCache.WidthPt = -1!
            m_bodyZOrderDirty = True
        End If
        ApplyRectLabelCached m_pool(slotIdx).FrozenRowBand, m_pool(slotIdx).FrzBandCache _
            , frzBandLeft, rowTop, frzBandW, m_rowHeight, bandBg, fmBorderStyleNone, 0
    Else
        HideRectLabelCached m_pool(slotIdx).FrozenRowBand, m_pool(slotIdx).FrzBandCache
    End If
    '
    If needBandColor And m_scrollColsWidthPt > 0.05! Then
        If m_pool(slotIdx).RowBand Is Nothing Then
            Set m_pool(slotIdx).RowBand = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "Row_" & slotIdx, False)
            InitSolidLine m_pool(slotIdx).RowBand, bandBg
            m_pool(slotIdx).RowBandCache.WidthPt = -1!
            m_bodyZOrderDirty = True
        End If
        ApplyRectLabelCached m_pool(slotIdx).RowBand, m_pool(slotIdx).RowBandCache _
            , 0!, rowTop, m_scrollColsWidthPt, m_rowHeight, bandBg, fmBorderStyleNone, 0
    Else
        HideRectLabelCached m_pool(slotIdx).RowBand, m_pool(slotIdx).RowBandCache
    End If
    '
    ' Lazy 2-row hollow horizontal gridline rectangles on odd rows (cuts H-grid controls in half & stops at last column!)
    If ((m_gridLines And lbGridHorizontal) <> 0) And isOddRow Then
        Dim hBoxTop As Single: hBoxTop = SnapY(rowTop - m_pxToPtY)
        Dim hBoxH As Single: hBoxH = m_hBoxHeightPt
        If m_frozenWidthPt > 0.05! And m_hasLeftBodyPane Then
            If m_pool(slotIdx).FrozenHorzLine Is Nothing Then
                Set m_pool(slotIdx).FrozenHorzLine = m_frozenBodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FHLn_" & slotIdx, False)
                InitHollowBox m_pool(slotIdx).FrozenHorzLine, m_gridLineColor
                m_pool(slotIdx).FrzHLineCache.WidthPt = -1!
                m_bodyZOrderDirty = True
            End If
            ApplyHollowBoxCached m_pool(slotIdx).FrozenHorzLine, m_pool(slotIdx).FrzHLineCache _
                , -m_linePtX, hBoxTop, SnapX(m_frozenWidthPt + 2! * m_linePtX), hBoxH, m_gridLineColor
        Else
            HideRectLabelCached m_pool(slotIdx).FrozenHorzLine, m_pool(slotIdx).FrzHLineCache
        End If
        If m_scrollColsWidthPt > 0.05! Then
            If m_pool(slotIdx).HorzLine Is Nothing Then
                Set m_pool(slotIdx).HorzLine = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HLn_" & slotIdx, False)
                InitHollowBox m_pool(slotIdx).HorzLine, m_gridLineColor
                m_pool(slotIdx).HLineCache.WidthPt = -1!
                m_bodyZOrderDirty = True
            End If
            ApplyHollowBoxCached m_pool(slotIdx).HorzLine, m_pool(slotIdx).HLineCache _
                , -m_linePtX, hBoxTop, SnapX(m_scrollColsWidthPt + 2! * m_linePtX), hBoxH, m_gridLineColor
        Else
            HideRectLabelCached m_pool(slotIdx).HorzLine, m_pool(slotIdx).HLineCache
        End If
    Else
        HideRectLabelCached m_pool(slotIdx).FrozenHorzLine, m_pool(slotIdx).FrzHLineCache
        HideRectLabelCached m_pool(slotIdx).HorzLine, m_pool(slotIdx).HLineCache
    End If
    '
    ' Render cells using UDT shadow caches + lazy display cache (zero redundant COM reads or Format$ churn!)
    Dim c As Long
    Dim textTop As Single: textTop = rowTop + m_cellTextOffsetY
    Dim canUseDispCache As Boolean: canUseDispCache = EnsureDisplayCache()
    '
    For c = 0 To m_colCount - 1
        If Not m_cols(c).Visible Or m_cols(c).Width <= 0! Or Not m_cols(c).Revealed Then
            HideSlotCellControls slotIdx, c
        Else
            Dim rawVal As Variant: rawVal = m_data(c, srcRow)
            Dim cellBg As Long: cellBg = rowBg
            Dim hasCustomCellBg As Boolean: hasCustomCellBg = False
            Dim cellFg As Long: cellFg = rowFg
            Dim cellBold As Boolean: cellBold = rowBold
            Dim cellItalic As Boolean: cellItalic = rowItalic
            Dim hasSwatchOvr As Boolean: hasSwatchOvr = False
            Dim swatchColor As Long: swatchColor = 0
            '
            If m_cellStyleCount > 0 Then
                If m_rowStyles(srcRow).HasCellOverrides Then
                    Dim ovrIdx As Long: ovrIdx = FindCellStyleIndex(srcRow, c)
                    If ovrIdx >= 0 Then
                        With m_cellStyles(ovrIdx).Style
                            If .HasBackColor Then cellBg = .BackColor: hasCustomCellBg = True
                            If .HasForeColor Then cellFg = .ForeColor
                            If .HasBold Then cellBold = .Bold
                            If .HasItalic Then cellItalic = .Italic
                            If .HasSwatchColor Then hasSwatchOvr = True: swatchColor = .SwatchColor
                        End With
                    End If
                End If
            End If
            '
            Dim evtBg As Long: evtBg = cellBg
            Dim evtFg As Long: evtFg = cellFg
            Dim evtBold As Boolean: evtBold = cellBold
            RaiseEvent FormatCell(srcRow, c, rawVal, evtBg, evtFg, evtBold)
            If evtBg <> cellBg Then
                cellBg = evtBg
                hasCustomCellBg = True
            End If
            cellFg = evtFg
            cellBold = evtBold
            '
            Dim colLeft As Single: colLeft = m_cols(c).Left
            Dim colW As Single: colW = m_cols(c).Width
            Dim isFrzCol As Boolean: isFrzCol = m_cols(c).IsFrozen
            '
            ' Per-cell background strictly for custom cell styles / FormatCell (2D cell selection uses 4 global boxes!)
            If Not isSel And hasCustomCellBg Then
                ApplyCellBgCached slotIdx, c, isFrzCol, colLeft, rowTop, colW, m_rowHeight, cellBg
            ElseIf m_pool(slotIdx).CellBgCache(c).Visible Then
                m_pool(slotIdx).CellBgs(c).Visible = False
                m_pool(slotIdx).CellBgCache(c).Visible = False
            End If
            '
            Dim dispFg As Long: dispFg = IIf(isSel, m_selectionForeColor, cellFg)
            Dim cType As lbColumnType: cType = m_cols(c).ColType
            '
            Select Case cType
                Case lbColColorSwatch
                    HideSlotCellText slotIdx, c
                    Dim hasValidSw As Boolean, swColor As Long
                    If hasSwatchOvr Then
                        swColor = swatchColor
                        hasValidSw = True
                    ElseIf VarType(rawVal) <> vbBoolean And Not IsEmpty(rawVal) And Not IsError(rawVal) And Not IsNull(rawVal) Then
                        If IsNumeric(rawVal) Then
                            hasValidSw = TryParseValidColorLong(CStr(rawVal), swColor)
                        End If
                    End If
                    If hasValidSw Then
                        ApplyCellShapeCached slotIdx, c, isFrzCol _
                            , m_cols(c).SwatchLeftPt, rowTop + m_swatchOffsetY _
                            , m_cols(c).SwatchWPt, m_swatchHPt, swColor, fmBorderStyleSingle _
                            , IIf(isSel, RGB(255, 255, 255), RGB(148, 163, 184))
                    Else
                        HideSlotCellShape slotIdx, c
                    End If
                '
                Case lbColColorBadge
                    Dim badgeColor As Long, hasBadgeSw As Boolean
                    If canUseDispCache Then
                        If m_dispState(c, srcRow) = 0 Then
                            Dim rawBadgeCol As Long, rawHasBadge As Boolean
                            ParseBadgeValue rawVal, False, 0, rawBadgeCol, m_dispText(c, srcRow), rawHasBadge
                            m_dispBadgeColor(c, srcRow) = rawBadgeCol
                            m_dispState(c, srcRow) = IIf(rawHasBadge, 2, 1)
                        End If
                        hasBadgeSw = hasSwatchOvr Or (m_dispState(c, srcRow) = 2)
                        badgeColor = IIf(hasSwatchOvr, swatchColor, m_dispBadgeColor(c, srcRow))
                        If hasBadgeSw Then
                            ApplyCellShapeCached slotIdx, c, isFrzCol _
                                , m_cols(c).BadgeSwatchLeftPt, rowTop + m_badgeBoxOffsetY _
                                , m_badgeBoxSzPt, m_badgeBoxSzPt, badgeColor, fmBorderStyleSingle _
                                , IIf(isSel, RGB(255, 255, 255), RGB(148, 163, 184))
                            ApplyTextCellCached slotIdx, c, m_cols(c).BadgeTextLeftPt, textTop _
                                , m_cols(c).BadgeTextWidthPt, m_dispText(c, srcRow) _
                                , fmTextAlignLeft, dispFg, False, cellBold, cellItalic, m_fontSize
                        Else
                            HideSlotCellShape slotIdx, c
                            ApplyTextCellCached slotIdx, c, m_cols(c).TextLeftPt, textTop _
                                , m_cols(c).TextWidthPt, m_dispText(c, srcRow) _
                                , fmTextAlignLeft, dispFg, False, cellBold, cellItalic, m_fontSize
                        End If
                    Else
                        Dim badgeText As String
                        ParseBadgeValue rawVal, hasSwatchOvr, swatchColor, badgeColor, badgeText, hasBadgeSw
                        If hasBadgeSw Then
                            ApplyCellShapeCached slotIdx, c, isFrzCol _
                                , m_cols(c).BadgeSwatchLeftPt, rowTop + m_badgeBoxOffsetY _
                                , m_badgeBoxSzPt, m_badgeBoxSzPt, badgeColor, fmBorderStyleSingle _
                                , IIf(isSel, RGB(255, 255, 255), RGB(148, 163, 184))
                            ApplyTextCellCached slotIdx, c, m_cols(c).BadgeTextLeftPt, textTop _
                                , m_cols(c).BadgeTextWidthPt, badgeText _
                                , fmTextAlignLeft, dispFg, False, cellBold, cellItalic, m_fontSize
                        Else
                            HideSlotCellShape slotIdx, c
                            ApplyTextCellCached slotIdx, c, m_cols(c).TextLeftPt, textTop _
                                , m_cols(c).TextWidthPt, badgeText _
                                , fmTextAlignLeft, dispFg, False, cellBold, cellItalic, m_fontSize
                        End If
                    End If
                '
                Case lbColCheckBox
                    Dim chkOn As Boolean
                    If Not IsError(rawVal) Then
                        If VarType(rawVal) = vbBoolean Then
                            chkOn = rawVal
                        ElseIf IsNumeric(rawVal) Then
                            chkOn = CBool(rawVal)
                        End If
                    End If
                    Dim chkSz As Single: chkSz = m_cols(c).ChkSzPt
                    Dim chkLeft As Single: chkLeft = m_cols(c).ChkLeftPt
                    Dim chkTop As Single: chkTop = rowTop + m_chkOffsetY
                    If chkOn Then
                        ApplyCellShapeCached slotIdx, c, isFrzCol, chkLeft, chkTop, chkSz, chkSz _
                            , IIf(isSel, RGB(255, 255, 255), m_selectionColor), fmBorderStyleSingle _
                            , IIf(isSel, RGB(255, 255, 255), m_selectionColor)
                        #If Mac Then
                            ApplyTextCellCached slotIdx, c, m_cols(c).ChkTxtLeftPt, chkTop _
                                , chkSz + 6!, m_chkGlyphStr, fmTextAlignCenter _
                                , IIf(isSel, m_selectionColor, RGB(255, 255, 255)) _
                                , True, True, False, m_chkFontSzPt
                        #Else
                            ApplyTextCellCached slotIdx, c, m_cols(c).ChkTxtLeftPt, chkTop _
                                , chkSz + 6!, m_chkGlyphStr, fmTextAlignCenter _
                                , IIf(isSel, m_selectionColor, RGB(255, 255, 255)) _
                                , True, False, False, m_chkFontSzPt
                        #End If
                    Else
                        ApplyCellShapeCached slotIdx, c, isFrzCol, chkLeft, chkTop, chkSz, chkSz _
                            , IIf(isSel, m_selectionColor, RGB(255, 255, 255)), fmBorderStyleSingle _
                            , IIf(isSel, RGB(255, 255, 255), RGB(148, 163, 184))
                        HideSlotCellText slotIdx, c
                    End If
                '
                Case lbColDataBar
                    Dim drewBar As Boolean: drewBar = False
                    If Not IsEmpty(rawVal) And Not IsError(rawVal) Then
                        If IsNumeric(rawVal) And VarType(rawVal) <> vbBoolean Then
                            EnsureColumnStats c
                            Dim span As Double: span = m_cols(c).MaxVal - m_cols(c).MinVal
                            Dim ratio As Double
                            If span > 0# Then
                                ratio = (CDbl(rawVal) - m_cols(c).MinVal) / span
                            ElseIf CDbl(rawVal) > 0# Then
                                ratio = 1#
                            End If
                            If ratio < 0# Then ratio = 0#
                            If ratio > 1# Then ratio = 1#
                            If ratio > 0.01# Then
                                ApplyCellShapeCached slotIdx, c, isFrzCol _
                                    , m_cols(c).BarLeftPt, rowTop + m_barOffsetY _
                                    , SnapX(MaxSng(2.25!, m_cols(c).BarMaxWPt * CSng(ratio))), m_barHPt _
                                    , IIf(isSel, BlendColor(m_selectionColor, RGB(255, 255, 255), 0.25!), m_cols(c).DataBarColor) _
                                    , fmBorderStyleNone, 0
                                drewBar = True
                            End If
                        End If
                    End If
                    If Not drewBar Then HideSlotCellShape slotIdx, c
                    If canUseDispCache Then
                        If m_dispState(c, srcRow) = 0 Then
                            m_dispText(c, srcRow) = FormatCellValue(rawVal, c)
                            m_dispState(c, srcRow) = 1
                        End If
                        ApplyTextCellCached slotIdx, c, m_cols(c).TextLeftPt, textTop _
                            , m_cols(c).TextWidthPt, m_dispText(c, srcRow) _
                            , m_cols(c).Align, dispFg, False, cellBold, cellItalic, m_fontSize
                    Else
                        ApplyTextCellCached slotIdx, c, m_cols(c).TextLeftPt, textTop _
                            , m_cols(c).TextWidthPt, FormatCellValue(rawVal, c) _
                            , m_cols(c).Align, dispFg, False, cellBold, cellItalic, m_fontSize
                    End If
                '
                Case Else ' lbColText
                    HideSlotCellShape slotIdx, c
                    If canUseDispCache Then
                        If m_dispState(c, srcRow) = 0 Then
                            m_dispText(c, srcRow) = FormatCellValue(rawVal, c)
                            m_dispState(c, srcRow) = 1
                        End If
                        ApplyTextCellCached slotIdx, c, m_cols(c).TextLeftPt, textTop _
                            , m_cols(c).TextWidthPt, m_dispText(c, srcRow) _
                            , m_cols(c).Align, dispFg, False, cellBold, cellItalic, m_fontSize
                    Else
                        ApplyTextCellCached slotIdx, c, m_cols(c).TextLeftPt, textTop _
                            , m_cols(c).TextWidthPt, FormatCellValue(rawVal, c) _
                            , m_cols(c).Align, dispFg, False, cellBold, cellItalic, m_fontSize
                    End If
            End Select
        End If
    Next c
    '
    For c = m_colCount To m_pool(slotIdx).CellCapCount - 1
        HideSlotCellControls slotIdx, c
    Next c
    '
    With m_pool(slotIdx)
        .BoundViewRow = vRow
        .BoundSrcRow = srcRow
        .BoundSelected = isSel
        .HasVisibleControls = True
        .TopPt = rowTop
        .ScrollBandW = m_scrollColsWidthPt
        .FrzWidthPt = m_frozenWidthPt
    End With
End Sub

' Drift-free vertical coordinate shift for Tier 2 (> MAX_SAFE_SCROLL_PT) sliding-window rows (zero COM reads, zero Format$!)
Private Sub ShiftPoolSlotVertical(ByVal slotIdx As Long, ByVal newRowTop As Single)
    Dim hBoxTop As Single: hBoxTop = SnapY(newRowTop - m_pxToPtY)
    Dim textTop As Single: textTop = newRowTop + m_cellTextOffsetY
    Dim chkTop As Single: chkTop = newRowTop + m_chkOffsetY
    '
    With m_pool(slotIdx)
        If .FrzBandCache.Visible Then
            .FrzBandCache.TopPt = newRowTop
            .FrozenRowBand.Top = newRowTop
        End If
        If .FrzHLineCache.Visible Then
            .FrzHLineCache.TopPt = hBoxTop
            .FrozenHorzLine.Top = hBoxTop
        End If
        If .RowBandCache.Visible Then
            .RowBandCache.TopPt = newRowTop
            .RowBand.Top = newRowTop
        End If
        If .HLineCache.Visible Then
            .HLineCache.TopPt = hBoxTop
            .HorzLine.Top = hBoxTop
        End If
        '
        Dim c As Long, nextTop As Single
        For c = 0 To m_colCount - 1
            If .CellBgCache(c).Visible Then
                .CellBgCache(c).TopPt = newRowTop
                .CellBgs(c).Top = newRowTop
            End If
            If .CellShapeCache(c).Visible Then
                Select Case m_cols(c).ColType
                    Case lbColColorSwatch: nextTop = newRowTop + m_swatchOffsetY
                    Case lbColColorBadge:  nextTop = newRowTop + m_badgeBoxOffsetY
                    Case lbColCheckBox:    nextTop = chkTop
                    Case Else:             nextTop = newRowTop + m_barOffsetY
                End Select
                .CellShapeCache(c).TopPt = nextTop
                .CellShapes(c).Top = nextTop
            End If
            If .CellCache(c).Visible Then
                nextTop = IIf(m_cols(c).ColType = lbColCheckBox, chkTop, textTop)
                .CellCache(c).TopPt = nextTop
                .Cells(c).Top = nextTop
            End If
        Next c
        .TopPt = newRowTop
    End With
End Sub

Private Sub ApplyRectLabelCached(ByVal rectLbl As MSForms.Label _
                               , ByRef cache As PoolRectCache _
                               , ByVal leftPt As Single _
                               , ByVal topPt As Single _
                               , ByVal widthPt As Single _
                               , ByVal heightPt As Single _
                               , ByVal bgColor As Long _
                               , ByVal bdStyle As MSForms.fmBorderStyle _
                               , ByVal bdColor As Long)
    With cache
        If .WidthPt < 0! Then
            rectLbl.Move leftPt, topPt, widthPt, heightPt
            rectLbl.BackColor = bgColor
            rectLbl.BorderStyle = bdStyle
            If bdStyle = fmBorderStyleSingle Then rectLbl.BorderColor = bdColor
            rectLbl.Visible = True
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = heightPt
            .BackColor = bgColor: .BorderStyle = bdStyle: .BorderColor = bdColor: .Visible = True
            Exit Sub
        End If
        '
        If Abs(.LeftPt - leftPt) > 0.05! Or Abs(.WidthPt - widthPt) > 0.05! Or Abs(.HeightPt - heightPt) > 0.05! Then
            rectLbl.Move leftPt, topPt, widthPt, heightPt
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = heightPt
        ElseIf Abs(.TopPt - topPt) > 0.05! Then
            rectLbl.Top = topPt
            .TopPt = topPt
        End If
        '
        If .BackColor <> bgColor Then
            rectLbl.BackColor = bgColor
            .BackColor = bgColor
        End If
        If .BorderStyle <> bdStyle Then
            rectLbl.BorderStyle = bdStyle
            .BorderStyle = bdStyle
        End If
        If bdStyle = fmBorderStyleSingle And .BorderColor <> bdColor Then
            rectLbl.BorderColor = bdColor
            .BorderColor = bdColor
        End If
        If Not .Visible Then
            rectLbl.Visible = True
            .Visible = True
        End If
    End With
End Sub

Private Sub HideRectLabelCached(ByVal rectLbl As MSForms.Label, ByRef cache As PoolRectCache)
    If cache.Visible Then
        rectLbl.Visible = False
        cache.Visible = False
    End If
End Sub

Private Sub ApplyTextCellCached(ByVal slotIdx As Long _
                              , ByVal colIdx As Long _
                              , ByVal leftPt As Single _
                              , ByVal topPt As Single _
                              , ByVal widthPt As Single _
                              , ByRef capText As String _
                              , ByVal alignVal As MSForms.fmTextAlign _
                              , ByVal fgColor As Long _
                              , ByVal isCheckGlyph As Boolean _
                              , ByVal isBold As Boolean _
                              , ByVal isItalic As Boolean _
                              , ByVal useSz As Single)
    If m_pool(slotIdx).Cells(colIdx) Is Nothing Then
        CreateSlotCellLabel slotIdx, colIdx, m_cols(colIdx).IsFrozen
    End If
    Dim hPt As Single: hPt = MaxSng(36!, m_cellLabelHeightPt)
    Dim lbl As MSForms.Label: Set lbl = m_pool(slotIdx).Cells(colIdx)
    Dim cellFnt As MSForms.NewFont: Set cellFnt = m_pool(slotIdx).CellFonts(colIdx)
    '
    With m_pool(slotIdx).CellCache(colIdx)
        If .WidthPt < 0! Then
            ' Cold cache: synchronize all properties once
            lbl.Move leftPt, topPt, widthPt, hPt
            lbl.Caption = capText
            lbl.TextAlign = alignVal
            lbl.ForeColor = fgColor
            Dim targetFont As String
            #If Mac Then
                targetFont = m_fontName
            #Else
                targetFont = IIf(isCheckGlyph, "Segoe UI Symbol", m_fontName)
            #End If
            If cellFnt.Name <> targetFont Then cellFnt.Name = targetFont
            If Abs(cellFnt.Size - useSz) > 0.05! Then cellFnt.Size = useSz
            ApplyFontFlagsSafe cellFnt, isBold, isItalic _
                , IIf(isCheckGlyph, False, m_fontUnderline), IIf(isCheckGlyph, False, m_fontStrikethrough)
            If Not lbl.Visible Then lbl.Visible = True
            '
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = hPt
            .Caption = capText: .Align = alignVal: .ForeColor = fgColor
            .IsCheckGlyph = isCheckGlyph: .FontSize = useSz
            .Bold = isBold: .Italic = isItalic: .Visible = True
            Exit Sub
        End If
        '
        ' Hot path: pure-VBA UDT comparisons (nanoseconds; touches COM only on actual diffs!)
        If Abs(.LeftPt - leftPt) > 0.05! Or Abs(.WidthPt - widthPt) > 0.05! Or Abs(.HeightPt - hPt) > 0.05! Then
            lbl.Move leftPt, topPt, widthPt, hPt
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = hPt
        ElseIf Abs(.TopPt - topPt) > 0.05! Then
            lbl.Top = topPt
            .TopPt = topPt
        End If
        '
        If .Caption <> capText Then
            lbl.Caption = capText
            .Caption = capText
        End If
        If .Align <> alignVal Then
            lbl.TextAlign = alignVal
            .Align = alignVal
        End If
        If .ForeColor <> fgColor Then
            lbl.ForeColor = fgColor
            .ForeColor = fgColor
        End If
        '
        If .IsCheckGlyph <> isCheckGlyph Then
            #If Mac Then
            #Else
                cellFnt.Name = IIf(isCheckGlyph, "Segoe UI Symbol", m_fontName)
            #End If
            ApplyFontFlagsSafe cellFnt, isBold, isItalic _
                , IIf(isCheckGlyph, False, m_fontUnderline), IIf(isCheckGlyph, False, m_fontStrikethrough)
            .IsCheckGlyph = isCheckGlyph
            .Bold = isBold
            .Italic = isItalic
        End If
        If Abs(.FontSize - useSz) > 0.05! Then
            cellFnt.Size = useSz
            .FontSize = useSz
        End If
        If .Bold <> isBold Then
            If isBold Then
                cellFnt.Weight = 700
            Else
                cellFnt.Weight = 400
            End If
            .Bold = isBold
        End If
        If .Italic <> isItalic Then
            SetFontItalicSafe cellFnt, isItalic
            .Italic = isItalic
        End If
        If Not .Visible Then
            lbl.Visible = True
            .Visible = True
        End If
    End With
End Sub

Private Sub ApplyCellBgCached(ByVal slotIdx As Long _
                            , ByVal colIdx As Long _
                            , ByVal isFrzCol As Boolean _
                            , ByVal leftPt As Single _
                            , ByVal topPt As Single _
                            , ByVal widthPt As Single _
                            , ByVal heightPt As Single _
                            , ByVal bgColor As Long)
    If m_pool(slotIdx).CellBgs(colIdx) Is Nothing Then
        Dim destFr As MSForms.Frame: Set destFr = IIf(isFrzCol, m_frozenBodyFrame, m_bodyFrame)
        Set m_pool(slotIdx).CellBgs(colIdx) = destFr.Controls.Add(PROG_LABEL, m_ctlPrefix & "CBg_" & slotIdx & "_" & colIdx, False)
        InitSolidLine m_pool(slotIdx).CellBgs(colIdx), bgColor
        m_pool(slotIdx).CellBgCache(colIdx).WidthPt = -1!
        m_bodyZOrderDirty = True
    End If
    '
    Dim rectLbl As MSForms.Label: Set rectLbl = m_pool(slotIdx).CellBgs(colIdx)
    With m_pool(slotIdx).CellBgCache(colIdx)
        If .WidthPt < 0! Then
            rectLbl.Move leftPt, topPt, widthPt, heightPt
            rectLbl.BackColor = bgColor
            rectLbl.Visible = True
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = heightPt
            .BackColor = bgColor: .Visible = True
            Exit Sub
        End If
        '
        If Abs(.LeftPt - leftPt) > 0.05! Or Abs(.WidthPt - widthPt) > 0.05! Or Abs(.HeightPt - heightPt) > 0.05! Then
            rectLbl.Move leftPt, topPt, widthPt, heightPt
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = heightPt
        ElseIf Abs(.TopPt - topPt) > 0.05! Then
            rectLbl.Top = topPt
            .TopPt = topPt
        End If
        '
        If .BackColor <> bgColor Then
            rectLbl.BackColor = bgColor
            .BackColor = bgColor
        End If
        If Not .Visible Then
            rectLbl.Visible = True
            .Visible = True
        End If
    End With
End Sub

Private Sub ApplyCellShapeCached(ByVal slotIdx As Long _
                               , ByVal colIdx As Long _
                               , ByVal isFrzCol As Boolean _
                               , ByVal leftPt As Single _
                               , ByVal topPt As Single _
                               , ByVal widthPt As Single _
                               , ByVal heightPt As Single _
                               , ByVal bgColor As Long _
                               , ByVal bdStyle As MSForms.fmBorderStyle _
                               , ByVal bdColor As Long)
    If m_pool(slotIdx).CellShapes(colIdx) Is Nothing Then
        Dim destFr As MSForms.Frame: Set destFr = IIf(isFrzCol, m_frozenBodyFrame, m_bodyFrame)
        Set m_pool(slotIdx).CellShapes(colIdx) = destFr.Controls.Add(PROG_LABEL, m_ctlPrefix & "CShp_" & slotIdx & "_" & colIdx, False)
        InitSolidLine m_pool(slotIdx).CellShapes(colIdx), bgColor
        m_pool(slotIdx).CellShapeCache(colIdx).WidthPt = -1!
        m_bodyZOrderDirty = True
    End If
    '
    Dim shpLbl As MSForms.Label: Set shpLbl = m_pool(slotIdx).CellShapes(colIdx)
    With m_pool(slotIdx).CellShapeCache(colIdx)
        If .WidthPt < 0! Then
            shpLbl.Move leftPt, topPt, widthPt, heightPt
            shpLbl.BackColor = bgColor
            shpLbl.BorderStyle = bdStyle
            If bdStyle = fmBorderStyleSingle Then shpLbl.BorderColor = bdColor
            shpLbl.Visible = True
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = heightPt
            .BackColor = bgColor: .BorderStyle = bdStyle: .BorderColor = bdColor: .Visible = True
            Exit Sub
        End If
        '
        If Abs(.LeftPt - leftPt) > 0.05! Or Abs(.WidthPt - widthPt) > 0.05! Or Abs(.HeightPt - heightPt) > 0.05! Then
            shpLbl.Move leftPt, topPt, widthPt, heightPt
            .LeftPt = leftPt: .TopPt = topPt: .WidthPt = widthPt: .HeightPt = heightPt
        ElseIf Abs(.TopPt - topPt) > 0.05! Then
            shpLbl.Top = topPt
            .TopPt = topPt
        End If
        '
        If .BackColor <> bgColor Then
            shpLbl.BackColor = bgColor
            .BackColor = bgColor
        End If
        If .BorderStyle <> bdStyle Then
            shpLbl.BorderStyle = bdStyle
            .BorderStyle = bdStyle
        End If
        If bdStyle = fmBorderStyleSingle And .BorderColor <> bdColor Then
            shpLbl.BorderColor = bdColor
            .BorderColor = bdColor
        End If
        If Not .Visible Then
            shpLbl.Visible = True
            .Visible = True
        End If
    End With
End Sub

Private Sub HideSlotCellText(ByVal slotIdx As Long, ByVal colIdx As Long)
    If m_pool(slotIdx).CellCache(colIdx).Visible Then
        m_pool(slotIdx).Cells(colIdx).Visible = False
        m_pool(slotIdx).CellCache(colIdx).Visible = False
    End If
End Sub

Private Sub HideSlotCellShape(ByVal slotIdx As Long, ByVal colIdx As Long)
    If m_pool(slotIdx).CellShapeCache(colIdx).Visible Then
        m_pool(slotIdx).CellShapes(colIdx).Visible = False
        m_pool(slotIdx).CellShapeCache(colIdx).Visible = False
    End If
End Sub

Private Sub HideSlotCellControls(ByVal slotIdx As Long, ByVal colIdx As Long)
    If m_pool(slotIdx).CellBgCache(colIdx).Visible Then
        m_pool(slotIdx).CellBgs(colIdx).Visible = False
        m_pool(slotIdx).CellBgCache(colIdx).Visible = False
    End If
    If m_pool(slotIdx).CellShapeCache(colIdx).Visible Then
        m_pool(slotIdx).CellShapes(colIdx).Visible = False
        m_pool(slotIdx).CellShapeCache(colIdx).Visible = False
    End If
    If m_pool(slotIdx).CellCache(colIdx).Visible Then
        m_pool(slotIdx).Cells(colIdx).Visible = False
        m_pool(slotIdx).CellCache(colIdx).Visible = False
    End If
End Sub

Private Sub HidePoolSlot(ByVal slotIdx As Long)
    With m_pool(slotIdx)
        .BoundViewRow = -1
        .HasVisibleControls = False
        HideRectLabelCached .FrozenRowBand, .FrzBandCache
        HideRectLabelCached .FrozenHorzLine, .FrzHLineCache
        HideRectLabelCached .RowBand, .RowBandCache
        HideRectLabelCached .HorzLine, .HLineCache
        Dim c As Long
        For c = 0 To .CellCapCount - 1
            HideSlotCellControls slotIdx, c
        Next c
    End With
End Sub

Private Sub HideAllPoolRows()
    Dim s As Long
    For s = 0 To m_poolCount - 1
        HidePoolSlot s
    Next s
    m_renderedFirstRow = -1
    m_renderedLastRow = -1
End Sub

Private Sub InvalidatePoolBindings()
    Dim s As Long
    For s = 0 To m_poolCount - 1
        m_pool(s).BoundViewRow = -1
    Next s
    m_anchorBgValid = False
    m_renderedFirstRow = -1
    m_renderedLastRow = -1
End Sub

Private Sub InvalidatePoolCellCaches()
    Dim s As Long, c As Long
    For s = 0 To m_poolCount - 1
        With m_pool(s)
            .BoundViewRow = -1
            .FrzBandCache.WidthPt = -1!
            .FrzHLineCache.WidthPt = -1!
            .RowBandCache.WidthPt = -1!
            .HLineCache.WidthPt = -1!
            For c = 0 To .CellCapCount - 1
                .CellCache(c).WidthPt = -1!
                .CellBgCache(c).WidthPt = -1!
                .CellShapeCache(c).WidthPt = -1!
            Next c
        End With
    Next s
    ResetOverlayRectCaches False
    m_anchorBgValid = False
    m_renderedFirstRow = -1
    m_renderedLastRow = -1
End Sub

'===============================================================================
' Frame Scroll Sync & Mouse/Keyboard Event Sinks
'===============================================================================
Private Sub AdjustVerticalScrollDelta(ByVal ActionY As MSForms.fmScrollAction _
                                    , ByVal curTop As Single _
                                    , ByVal maxTop As Single _
                                    , ByVal ActualDy As MSForms.ReturnSingle)
    If ActualDy.Value = 0! Then Exit Sub
    '
    If ActionY = fmScrollActionLineUp Or ActionY = fmScrollActionLineDown Then
        m_tier2ScrollCarry = 0!
        If Not m_scaledScrollMode Then
            Dim stepped As Single: stepped = Sgn(ActualDy.Value) * m_rowHeight
            ActualDy.Value = ClampSng(curTop + stepped, 0!, maxTop) - curTop
        ElseIf maxTop > 0! Then
            Dim nLines As Long: nLines = MaxLng(1, CLng(Round(Abs(ActualDy.Value) / m_rowHeight, 0)))
            Dim maxTopRow As Long: maxTopRow = MaxLng(1, m_viewCount - MaxLng(1, Int(m_bodyFrame.InsideHeight / m_rowHeight)))
            Dim nextRow As Long: nextRow = ClampLng(m_topViewRow + CLng(Sgn(ActualDy.Value)) * nLines, 0, maxTopRow)
            ActualDy.Value = CSng(CDbl(nextRow) / CDbl(maxTopRow)) * maxTop - curTop
        End If
    ElseIf ActionY = fmScrollActionPageUp Or ActionY = fmScrollActionPageDown Then
        m_tier2ScrollCarry = 0!
        Dim pageRows As Long: pageRows = MaxLng(1, FullVisibleRows())
        If Not m_scaledScrollMode Then
            Dim pageStep As Single: pageStep = CSng(pageRows) * m_rowHeight * Sgn(ActualDy.Value)
            ActualDy.Value = ClampSng(curTop + pageStep, 0!, maxTop) - curTop
        ElseIf maxTop > 0! Then
            Dim maxTopRowPg As Long: maxTopRowPg = MaxLng(1, m_viewCount - pageRows)
            Dim nextRowPg As Long: nextRowPg = ClampLng(m_topViewRow + CLng(Sgn(ActualDy.Value)) * pageRows, 0, maxTopRowPg)
            ActualDy.Value = CSng(CDbl(nextRowPg) / CDbl(maxTopRowPg)) * maxTop - curTop
        End If
    ElseIf m_scaledScrollMode And ActionY = fmScrollActionPropertyChange And maxTop > 0! Then
        ' Scale MouseScroll wheel/touchpad point deltas into Tier 2 compressed scroll space
        ' so 1 wheel notch scrolls the exact same number of rows regardless of total row count!
        If Abs(ActualDy.Value) < maxTop * 0.5! Then
            Dim maxTopRowWh As Long: maxTopRowWh = MaxLng(1, m_viewCount - MaxLng(1, Int(m_bodyFrame.InsideHeight / m_rowHeight)))
            Dim rawSpanPt As Double: rawSpanPt = CDbl(maxTopRowWh) * CDbl(m_rowHeight)
            If rawSpanPt > CDbl(maxTop) Then
                If m_tier2ScrollCarry <> 0! And Sgn(ActualDy.Value) <> Sgn(m_tier2ScrollCarry) Then
                    m_tier2ScrollCarry = 0!
                End If
                Dim scaledDy As Single
                scaledDy = CSng(CDbl(ActualDy.Value) * (CDbl(maxTop) / rawSpanPt)) + m_tier2ScrollCarry
                Dim stepDy As Single
                If CDbl(maxTop) * m_ptToPxY >= CDbl(maxTopRowWh) Then
                    stepDy = CSng(Fix(CDbl(scaledDy) * m_ptToPxY)) * m_pxToPtY
                Else
                    stepDy = CSng(Fix(CDbl(scaledDy) * 20#)) * 0.05!
                End If
                m_tier2ScrollCarry = scaledDy - stepDy
                ActualDy.Value = ClampSng(curTop + stepDy, 0!, maxTop) - curTop
            End If
        Else
            m_tier2ScrollCarry = 0!
        End If
    Else
        m_tier2ScrollCarry = 0!
    End If
End Sub

Private Sub m_bodyFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                             , ByVal ActionY As MSForms.fmScrollAction _
                             , ByVal RequestDx As Single _
                             , ByVal RequestDy As Single _
                             , ByVal ActualDx As MSForms.ReturnSingle _
                             , ByVal ActualDy As MSForms.ReturnSingle)
    If m_openingInputBox Then
        ActualDx.Value = 0!
        ActualDy.Value = 0!
        Exit Sub
    End If
    If m_inScrollSync Or Not m_isInitialized Then Exit Sub
    If ActualDx.Value = 0! And ActualDy.Value = 0! Then Exit Sub
    '
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    m_inScrollSync = True
    '
    Dim curLeft As Single: curLeft = m_bodyFrame.ScrollLeft
    Dim curTop As Single: curTop = m_bodyFrame.ScrollTop
    Dim maxLeft As Single: maxLeft = m_maxScrollLeft
    Dim maxTop As Single: maxTop = m_maxScrollTop
    '
    If ActualDy.Value <> 0! Then
        AdjustVerticalScrollDelta ActionY, curTop, maxTop, ActualDy
    End If
    '
    Dim nextLeft As Single: nextLeft = ClampSng(curLeft + ActualDx.Value, 0!, maxLeft)
    Dim nextTop As Single: nextTop = SnapScrollTopPt(curTop + ActualDy.Value, maxTop)
    ActualDx.Value = nextLeft - curLeft
    ActualDy.Value = nextTop - curTop
    '
    ' Ultra-fast pure horizontal scroll path: static full-canvas overlays mean ONLY header ScrollLeft syncs!
    If Abs(nextTop - curTop) < 0.005! Then
        ActualDy.Value = 0!
        If Abs(nextLeft - curLeft) >= 0.05! Then
            If m_hasHeaderPane Then m_headerFrame.ScrollLeft = nextLeft
            If m_hasSummaryPane Then m_summaryFrame.ScrollLeft = nextLeft
            If m_viewCount = 0 Then
                If m_emptyLabel.Visible Then m_emptyLabel.Left = nextLeft
            Else
                EnsureHorizontalRevealAt nextLeft, curTop
            End If
        End If
        m_inScrollSync = False
        Exit Sub
    End If
    '
    ' Suppress active row/gutter hover once when scrolling starts (avoids trailing hover & DoEvents repaints)
    If m_hoverViewRow >= 0 Then SetHoverViewRow -1
    If m_hoverGutterRow >= 0 Then SetHoverGutterRow -1
    '
    If Abs(nextLeft - curLeft) >= 0.05! Then
        If m_hasHeaderPane Then m_headerFrame.ScrollLeft = nextLeft
        If m_hasSummaryPane Then m_summaryFrame.ScrollLeft = nextLeft
    End If
    '
    ' Pre-render newly entering rows offscreen FIRST, then scroll frozen pane so ScrollWindowEx paints once!
    RenderAtScrollTarget nextLeft, nextTop
    If m_hasLeftBodyPane Then
        If Abs(m_frozenBodyFrame.ScrollTop - nextTop) > 0.005! Then
            m_frozenBodyFrame.ScrollTop = nextTop
        End If
    End If
    m_inScrollSync = False
End Sub

' Allows VBA-UserForm-MouseScroll to scroll seamlessly even when hovering the Frozen Pane!
Private Sub m_frozenBodyFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                   , ByVal ActionY As MSForms.fmScrollAction _
                                   , ByVal RequestDx As Single _
                                   , ByVal RequestDy As Single _
                                   , ByVal ActualDx As MSForms.ReturnSingle _
                                   , ByVal ActualDy As MSForms.ReturnSingle)
    If m_openingInputBox Then
        ActualDx.Value = 0!
        ActualDy.Value = 0!
        Exit Sub
    End If
    If m_inScrollSync Or Not m_isInitialized Then Exit Sub
    ActualDx.Value = 0!
    If ActualDy.Value = 0! Then Exit Sub
    '
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    m_inScrollSync = True
    '
    Dim curTop As Single: curTop = m_bodyFrame.ScrollTop
    Dim maxTop As Single: maxTop = m_maxScrollTop
    AdjustVerticalScrollDelta ActionY, curTop, maxTop, ActualDy
    '
    Dim nextTop As Single: nextTop = SnapScrollTopPt(curTop + ActualDy.Value, maxTop)
    If Abs(nextTop - curTop) >= 0.005! Then
        ActualDy.Value = nextTop - m_frozenBodyFrame.ScrollTop
        If m_hoverViewRow >= 0 Then SetHoverViewRow -1
        If m_hoverGutterRow >= 0 Then SetHoverGutterRow -1
        RenderAtScrollTarget m_bodyFrame.ScrollLeft, nextTop
        m_bodyFrame.ScrollTop = nextTop
    Else
        ActualDy.Value = 0!
    End If
    m_inScrollSync = False
End Sub

' Syncs horizontal Shift+Wheel / touchpad scrolling when hovering over column headers
Private Sub m_headerFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                               , ByVal ActionY As MSForms.fmScrollAction _
                               , ByVal RequestDx As Single _
                               , ByVal RequestDy As Single _
                               , ByVal ActualDx As MSForms.ReturnSingle _
                               , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDy.Value = 0!
    If m_inScrollSync Or Not m_isInitialized Then Exit Sub
    If ActualDx.Value = 0! Then Exit Sub
    '
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    m_inScrollSync = True
    '
    Dim nextLeft As Single: nextLeft = ClampSng(m_headerFrame.ScrollLeft + ActualDx.Value, 0!, m_maxScrollLeft)
    ActualDx.Value = nextLeft - m_headerFrame.ScrollLeft
    m_bodyFrame.ScrollLeft = nextLeft
    If m_hasSummaryPane Then m_summaryFrame.ScrollLeft = nextLeft
    If m_viewCount = 0 Then
        If m_emptyLabel.Visible Then m_emptyLabel.Left = nextLeft
    Else
        EnsureHorizontalRevealAt nextLeft, m_bodyFrame.ScrollTop
    End If
    m_inScrollSync = False
End Sub

Private Sub m_summaryFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                , ByVal ActionY As MSForms.fmScrollAction _
                                , ByVal RequestDx As Single _
                                , ByVal RequestDy As Single _
                                , ByVal ActualDx As MSForms.ReturnSingle _
                                , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDy.Value = 0!
    If m_inScrollSync Or Not m_isInitialized Then Exit Sub
    If ActualDx.Value = 0! Then Exit Sub
    '
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    m_inScrollSync = True
    '
    Dim nextLeft As Single: nextLeft = ClampSng(m_summaryFrame.ScrollLeft + ActualDx.Value, 0!, m_maxScrollLeft)
    ActualDx.Value = nextLeft - m_summaryFrame.ScrollLeft
    m_bodyFrame.ScrollLeft = nextLeft
    If m_hasHeaderPane Then m_headerFrame.ScrollLeft = nextLeft
    If m_viewCount = 0 Then
        If m_emptyLabel.Visible Then m_emptyLabel.Left = nextLeft
    Else
        EnsureHorizontalRevealAt nextLeft, m_bodyFrame.ScrollTop
    End If
    m_inScrollSync = False
End Sub

Private Sub m_frozenSummaryFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                      , ByVal ActionY As MSForms.fmScrollAction _
                                      , ByVal RequestDx As Single _
                                      , ByVal RequestDy As Single _
                                      , ByVal ActualDx As MSForms.ReturnSingle _
                                      , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDx.Value = 0!
    ActualDy.Value = 0!
End Sub

Private Sub m_frozenHeaderFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                     , ByVal ActionY As MSForms.fmScrollAction _
                                     , ByVal RequestDx As Single _
                                     , ByVal RequestDy As Single _
                                     , ByVal ActualDx As MSForms.ReturnSingle _
                                     , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDx.Value = 0!
    ActualDy.Value = 0!
End Sub

' Lock internal frames at 100% zoom so accidental Ctrl+Wheel never desynchronizes panes
Private Sub m_hostFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_searchFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_fltDropTopFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_frozenHeaderFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_headerFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_frozenBodyFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_bodyFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_fltDropListFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_fltDropCondFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_frozenSummaryFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_summaryFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_ctxMenuFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_clrPickFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_toolbarFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_fltDropBotFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_fltOpMenuFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_toolbarFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                , ByVal ActionY As MSForms.fmScrollAction _
                                , ByVal RequestDx As Single _
                                , ByVal RequestDy As Single _
                                , ByVal ActualDx As MSForms.ReturnSingle _
                                , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDx.Value = 0!
    ActualDy.Value = 0!
End Sub

Private Sub m_fltDropBotFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                   , ByVal ActionY As MSForms.fmScrollAction _
                                   , ByVal RequestDx As Single _
                                   , ByVal RequestDy As Single _
                                   , ByVal ActualDx As MSForms.ReturnSingle _
                                   , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDx.Value = 0!
    ActualDy.Value = 0!
End Sub

Private Sub m_fltOpMenuFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                  , ByVal ActionY As MSForms.fmScrollAction _
                                  , ByVal RequestDx As Single _
                                  , ByVal RequestDy As Single _
                                  , ByVal ActualDx As MSForms.ReturnSingle _
                                  , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDx.Value = 0!
    If m_fltOpMenuFrame Is Nothing Then
        ActualDy.Value = 0!
        Exit Sub
    End If
    If m_fltOpMenuFrame.ScrollBars = fmScrollBarsNone Then
        ActualDy.Value = 0!
        Exit Sub
    End If
    Dim curTop As Single: curTop = m_fltOpMenuFrame.ScrollTop
    Dim maxTop As Single: maxTop = MaxSng(0!, m_fltOpMenuFrame.ScrollHeight - m_fltOpMenuFrame.InsideHeight)
    ActualDy.Value = ClampSng(curTop + ActualDy.Value, 0!, maxTop) - curTop
End Sub

Private Sub m_clrPickFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                , ByVal ActionY As MSForms.fmScrollAction _
                                , ByVal RequestDx As Single _
                                , ByVal RequestDy As Single _
                                , ByVal ActualDx As MSForms.ReturnSingle _
                                , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDx.Value = 0!
    ActualDy.Value = 0!
End Sub

Private Sub m_ctxMenuFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                , ByVal ActionY As MSForms.fmScrollAction _
                                , ByVal RequestDx As Single _
                                , ByVal RequestDy As Single _
                                , ByVal ActualDx As MSForms.ReturnSingle _
                                , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDx.Value = 0!
    If m_ctxMenuFrame Is Nothing Then
        ActualDy.Value = 0!
        Exit Sub
    End If
    If m_ctxMenuFrame.ScrollBars = fmScrollBarsNone Then
        ActualDy.Value = 0!
        Exit Sub
    End If
    Dim curTop As Single: curTop = m_ctxMenuFrame.ScrollTop
    Dim maxTop As Single: maxTop = MaxSng(0!, m_ctxMenuFrame.ScrollHeight - m_ctxMenuFrame.InsideHeight)
    ActualDy.Value = ClampSng(curTop + ActualDy.Value, 0!, maxTop) - curTop
End Sub

Private Sub m_ctxMenuFrame_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyNavigation KeyCode, Shift
End Sub

Private Sub m_clrPickFrame_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyNavigation KeyCode, Shift
End Sub

Private Sub m_frozenSummaryOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_enabled Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    Me.SetFocus
End Sub

Private Sub m_frozenSummaryOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverToolbarItem -1
    SetHoverFilterBtn -1
End Sub

Private Sub m_summaryOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_enabled Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    Me.SetFocus
End Sub

Private Sub m_summaryOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverToolbarItem -1
    SetHoverFilterBtn -1
End Sub

Private Sub RenderAtScrollTarget(ByVal targetLeft As Single, ByVal targetTop As Single)
    If m_viewCount = 0 Or m_poolCount <= 0 Then
        HideAllBodyOverlays
        Exit Sub
    End If
    '
    If RevealVisibleColumns(targetLeft, m_bodyInW) Then
        EnsurePoolCapacity m_poolCount
        InvalidatePoolBindings
    End If
    '
    Dim bodyInH As Single: bodyInH = m_bodyInH
    Dim firstRow As Long, visSlots As Long
    visSlots = Int(bodyInH / m_rowHeight) + 2
    If visSlots > m_poolCount Then visSlots = m_poolCount
    '
    If Not m_scaledScrollMode Then
        firstRow = Int(targetTop / m_rowHeight)
        If firstRow < 0 Then firstRow = 0
    Else
        Dim maxScroll As Single: maxScroll = MaxSng(1!, m_maxScrollTop)
        Dim maxTopRow As Long: maxTopRow = m_viewCount - MaxLng(1, Int(bodyInH / m_rowHeight))
        If maxTopRow < 0 Then maxTopRow = 0
        firstRow = CLng(Round((targetTop / maxScroll) * CDbl(maxTopRow), 0))
        If firstRow < 0 Then firstRow = 0
        If firstRow > maxTopRow Then firstRow = maxTopRow
    End If
    m_topViewRow = firstRow
    '
    Dim lastRow As Long: lastRow = firstRow + visSlots - 1
    If lastRow >= m_viewCount Then lastRow = m_viewCount - 1
    Dim snappedTargetTop As Single: snappedTargetTop = SnapY(targetTop)
    '
    ' Sub-row fast exit: when smooth touchpad/scrollbar micro-deltas haven't crossed a row boundary,
    ' MSForms native ScrollWindowEx blits existing pixels in hardware with ZERO COM calls!
    If Not m_bodyZOrderDirty Then
        If firstRow = m_renderedFirstRow And lastRow = m_renderedLastRow And Abs(m_scrollColsWidthPt - m_renderedScrollBandW) < 0.1! Then
            If Not m_scaledScrollMode Then Exit Sub
            If Abs(snappedTargetTop - m_renderedTier2Top) < 0.05! Then Exit Sub
        End If
    End If
    '
    m_renderStamp = m_renderStamp + 1
    If m_renderStamp > 2000000000 Then
        Erase m_usedSlotStamp
        m_usedSlotStampCap = 0
        m_renderStamp = 1
    End If
    If m_poolCount > m_usedSlotStampCap Then
        ReDim m_usedSlotStamp(0 To m_poolCount - 1)
        m_usedSlotStampCap = m_poolCount
    End If
    '
    Dim vRow As Long, slotIdx As Long, rowTop As Single
    For vRow = firstRow To lastRow
        slotIdx = vRow Mod m_poolCount
        If Not m_scaledScrollMode Then
            rowTop = SnapY(CSng(vRow) * m_rowHeight)
        Else
            rowTop = SnapY(snappedTargetTop + CSng(vRow - firstRow) * m_rowHeight)
        End If
        m_usedSlotStamp(slotIdx) = m_renderStamp
        RenderRowSlot slotIdx, vRow, rowTop, False
    Next vRow
    '
    Dim s As Long
    For s = 0 To m_poolCount - 1
        If m_usedSlotStamp(s) <> m_renderStamp Then
            If m_pool(s).HasVisibleControls Then HidePoolSlot s
        End If
    Next s
    '
    m_renderedFirstRow = firstRow
    m_renderedLastRow = lastRow
    m_renderedTier2Top = snappedTargetTop
    m_renderedScrollBandW = m_scrollColsWidthPt
    '
    UpdateViewportOverlays firstRow, lastRow, snappedTargetTop
    If m_bodyZOrderDirty Then RebuildBodyZOrderStack
End Sub

'-------------------------------------------------------------------------------
' Header Overlay Events (Frozen & Scrollable Quadrants)
'-------------------------------------------------------------------------------
Private Sub m_frozenHeaderOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleHeaderMouseDown True, Button, Shift, X, Y
End Sub

Private Sub m_frozenHeaderOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleHeaderMouseMove True, Button, Shift, X, Y
End Sub

Private Sub m_frozenHeaderOverlay_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleHeaderMouseUp
End Sub

Private Sub m_frozenHeaderOverlay_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    HandleHeaderDblClick Cancel
End Sub

Private Sub m_headerOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleHeaderMouseDown False, Button, Shift, X, Y
End Sub

Private Sub m_headerOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleHeaderMouseMove False, Button, Shift, X, Y
End Sub

Private Sub m_headerOverlay_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleHeaderMouseUp
End Sub

Private Sub m_headerOverlay_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    HandleHeaderDblClick Cancel
End Sub

Private Sub HandleHeaderMouseDown(ByVal inFrozenPane As Boolean, ByVal Button As Integer, ByVal Shift As Integer, ByVal paneX As Single, ByVal Y As Single)
    If Not m_enabled Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    m_resizeColIndex = -1
    '
    If Not m_showHeaders Or Y > m_headerHeight Then
        If m_fltDropOpen Then CloseFilterDropdown
        Me.SetFocus
        Exit Sub
    End If
    '
    If Button = 2 Then
        If m_fltDropOpen Then CloseFilterDropdown
        Me.SetFocus
        If m_enableContextMenu Then
            Dim hdrRClickCol As Long: hdrRClickCol = HitTestColumn(inFrozenPane, paneX)
            Dim hdrHostX As Single
            hdrHostX = IIf(inFrozenPane, m_frozenHeaderFrame.Left + paneX, m_headerFrame.Left + (paneX - m_headerFrame.ScrollLeft))
            OpenHeaderContextMenu hdrRClickCol, hdrHostX, m_headerFrame.Top + Y
        End If
        Exit Sub
    ElseIf Button <> 1 Then
        If m_fltDropOpen Then CloseFilterDropdown
        Me.SetFocus
        Exit Sub
    End If
    '
    ' 0. Check top-left Select-All Corner box (left of frozen headers)
    If inFrozenPane And m_showRowSelector And paneX >= 0! And paneX < GutterWidthPt() Then
        If m_fltDropOpen Then CloseFilterDropdown
        Me.SetFocus
        If Not m_locked And m_viewCount > 0 Then
            If m_multiSelect = fmMultiSelectSingle Then
                ClearCellSelectionState
                ProcessRowSelection 0, True, 0
            Else
                SelectAll
            End If
            PaintCornerSelectAll
        End If
        Exit Sub
    End If
    '
    ' 1. Check Excel-style header-right Filter Dropdown button first
    Dim fltBtnCol As Long: fltBtnCol = HitTestHeaderFilterBtn(inFrozenPane, paneX, Y)
    If fltBtnCol >= 0 Then
        If m_fltDropOpen And m_fltDropMode = dpmFilter And m_fltDropCol = fltBtnCol Then
            CloseFilterDropdown
            Me.SetFocus
        Else
            OpenFilterDropdown fltBtnCol
        End If
        Exit Sub
    End If
    '
    ' 2. Check column resize divider grip
    If m_allowColResize Then
        Dim divCol As Long: divCol = HitTestColumnDivider(inFrozenPane, paneX)
        If divCol >= 0 Then
            If m_fltDropOpen Then CloseFilterDropdown
            Me.SetFocus
            m_isResizingCol = True
            m_resizeColIndex = divCol
            m_resizeStartX = IIf(inFrozenPane, paneX, paneX - m_headerFrame.ScrollLeft)
            m_resizeStartWidth = m_cols(divCol).Width
            Exit Sub
        End If
    End If
    '
    ' 3. Header click -> Sort
    If m_fltDropOpen Then CloseFilterDropdown
    Me.SetFocus
    '
    Dim hitCol As Long: hitCol = HitTestColumn(inFrozenPane, paneX)
    If hitCol >= 0 Then
        Dim cancelSort As Boolean
        RaiseEvent HeaderClick(hitCol, Shift, cancelSort)
        If Not cancelSort And m_cols(hitCol).Sortable And m_cols(hitCol).ColType <> lbColColorSwatch Then
            Dim curDir As lbSortDirection: curDir = GetColumnSortDirection(hitCol)
            Dim nextDir As lbSortDirection
            Select Case curDir
                Case lbSortNone:       nextDir = lbSortAscending
                Case lbSortAscending:  nextDir = lbSortDescending
                Case lbSortDescending: nextDir = lbSortNone
            End Select
            Dim appendSort As Boolean: appendSort = ((Shift And 1) <> 0) Or IsShiftDown()
            SortBy hitCol, nextDir, appendSort
        End If
    End If
End Sub

Private Sub HandleHeaderMouseMove(ByVal inFrozenPane As Boolean, ByVal Button As Integer, ByVal Shift As Integer, ByVal paneX As Single, ByVal Y As Single)
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearOpenPopupHovers
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverToolbarItem -1
    If m_fltDropOpen Then ClearFilterDropHover
    '
    If m_isResizingCol Then
        If (Button And 1) = 0 Then
            m_isResizingCol = False
        Else
            SetHoverCorner False
            SetHoverFilterBtn -1
            Dim curViewX As Single: curViewX = IIf(inFrozenPane, paneX, paneX - m_headerFrame.ScrollLeft)
            Dim newW As Single: newW = SnapX(m_resizeStartWidth + (curViewX - m_resizeStartX))
            If newW < MIN_COL_WIDTH_PT Then newW = MIN_COL_WIDTH_PT
            If Abs(m_cols(m_resizeColIndex).Width - newW) >= m_pxToPtX Then
                m_cols(m_resizeColIndex).FlexWeight = 0!
                m_cols(m_resizeColIndex).Width = newW
                UpdateLayout
                RefreshAll
            End If
            Exit Sub
        End If
    End If
    '
    Dim inCorner As Boolean
    inCorner = (inFrozenPane And m_showHeaders And m_showRowSelector And Y >= 0! And Y <= m_headerHeight And paneX >= 0! And paneX < GutterWidthPt())
    SetHoverCorner inCorner
    If inCorner Then
        SetHoverFilterBtn -1
        If m_frozenHeaderOverlay.MousePointer <> fmMousePointerDefault Then
            m_frozenHeaderOverlay.MousePointer = fmMousePointerDefault
        End If
        Exit Sub
    End If
    '
    Dim hitBtnCol As Long: hitBtnCol = HitTestHeaderFilterBtn(inFrozenPane, paneX, Y)
    SetHoverFilterBtn hitBtnCol
    '
    Dim targetOverlay As MSForms.Image
    Set targetOverlay = IIf(inFrozenPane, m_frozenHeaderOverlay, m_headerOverlay)
    If hitBtnCol < 0 And m_allowColResize And m_showHeaders And Y <= m_headerHeight Then
        Dim divCol As Long: divCol = HitTestColumnDivider(inFrozenPane, paneX)
        Dim wantPtr As MSForms.fmMousePointer
        wantPtr = IIf(divCol >= 0, fmMousePointerSizeWE, fmMousePointerDefault)
        If targetOverlay.MousePointer <> wantPtr Then targetOverlay.MousePointer = wantPtr
    ElseIf targetOverlay.MousePointer <> fmMousePointerDefault Then
        targetOverlay.MousePointer = fmMousePointerDefault
    End If
End Sub

Private Sub HandleHeaderMouseUp()
    m_isResizingCol = False
End Sub

Private Sub HandleHeaderDblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Not m_enabled Then Exit Sub
    If m_allowColResize And m_resizeColIndex >= 0 And m_resizeColIndex < m_colCount Then
        m_isResizingCol = False
        AutoFitColumns m_resizeColIndex
        m_resizeColIndex = -1
        Cancel = True
    End If
End Sub

'-------------------------------------------------------------------------------
' Body Overlay Events (Frozen & Scrollable Quadrants)
'-------------------------------------------------------------------------------
Private Sub m_frozenBodyOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleBodyMouseDown True, Button, Shift, X, Y - m_frozenBodyFrame.ScrollTop
End Sub

Private Sub m_frozenBodyOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleBodyMouseMove True, Button, Shift, X, Y - m_frozenBodyFrame.ScrollTop
End Sub

Private Sub m_frozenBodyOverlay_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    m_isMouseDragging = False
    m_dragInGutter = False
End Sub

Private Sub m_frozenBodyOverlay_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    HandleBodyDblClick Cancel
End Sub

Private Sub m_bodyOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleBodyMouseDown False, Button, Shift, X - m_bodyFrame.ScrollLeft, Y - m_bodyFrame.ScrollTop
End Sub

Private Sub m_bodyOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HandleBodyMouseMove False, Button, Shift, X - m_bodyFrame.ScrollLeft, Y - m_bodyFrame.ScrollTop
End Sub

Private Sub m_bodyOverlay_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    m_isMouseDragging = False
    m_dragInGutter = False
End Sub

Private Sub m_bodyOverlay_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    HandleBodyDblClick Cancel
End Sub

Private Sub HandleBodyMouseDown(ByVal inFrozenPane As Boolean, ByVal Button As Integer, ByVal Shift As Integer, ByVal rawX As Single, ByVal viewportY As Single)
    If Not m_enabled Then Exit Sub
    m_lastDownValidCell = False
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    Me.SetFocus
    '
    Dim vRow As Long: vRow = HitTestViewRow(viewportY)
    If vRow < 0 Or vRow >= m_viewCount Then Exit Sub
    '
    Dim gutW As Single: gutW = GutterWidthPt()
    Dim inGutter As Boolean: inGutter = (inFrozenPane And gutW > 0! And rawX >= 0! And rawX < gutW)
    m_lastDownInGutter = inGutter
    '
    If inGutter Then
        If Button = 1 And Not m_locked Then
            m_isMouseDragging = True
            m_dragInGutter = True
            ClearCellSelectionState
            If Not IsVisibleCol(m_activeCol) Then
                m_activeCol = MaxLng(0, FirstVisibleColumn())
            End If
            ProcessRowSelection vRow, True, Shift
            PaintCornerSelectAll
        ElseIf Button = 2 Then
            Dim gutCol As Long: gutCol = MaxLng(0, FirstVisibleColumn())
            If Not m_locked Then
                If Not m_selected(m_viewMap(vRow)) Then
                    ClearCellSelectionState
                    If Not IsVisibleCol(m_activeCol) Then m_activeCol = gutCol
                    ProcessRowSelection vRow, True, 0
                    PaintCornerSelectAll
                End If
            End If
            If m_enableContextMenu And gutCol < m_colCount Then
                OpenCellContextMenu vRow, gutCol, m_frozenBodyFrame.Left + rawX, m_bodyFrame.Top + viewportY
            End If
        End If
        If Button = 1 Then RaiseEvent Click
        Exit Sub
    End If
    '
    Dim paneX As Single: paneX = IIf(inFrozenPane, rawX, m_bodyFrame.ScrollLeft + rawX)
    Dim hitCol As Long: hitCol = HitTestColumn(inFrozenPane, paneX)
    If hitCol < 0 Then Exit Sub
    '
    If Button = 1 Then
        m_lastDownValidCell = True
        If Not m_locked Then
            Dim shiftHeld As Boolean: shiftHeld = ((Shift And 1) <> 0) Or IsShiftDown()
            m_isMouseDragging = True
            m_dragInGutter = False
            ProcessCellSelection vRow, hitCol, shiftHeld
            PaintCornerSelectAll
            '
            ' Toggle interactive checkbox on direct unmodified left-click if column is Editable
            If Not shiftHeld Then
                If m_cols(hitCol).ColType = lbColCheckBox And m_cols(hitCol).Editable Then
                    ToggleCheckBoxCell vRow, hitCol
                    vRow = m_activeViewRow
                End If
            End If
        End If
    ElseIf Button = 2 Then
        If Not m_locked Then
            Dim inExistingSel As Boolean
            If Me.HasCellSelection Then
                inExistingSel = (vRow >= m_selRow1 And vRow <= m_selRow2 And hitCol >= m_selCol1 And hitCol <= m_selCol2)
            Else
                inExistingSel = m_selected(m_viewMap(vRow))
                If inExistingSel Then
                    Dim prevRClickRow As Long: prevRClickRow = m_activeViewRow
                    Dim prevRClickCol As Long: prevRClickCol = m_activeCol
                    m_activeViewRow = vRow
                    m_activeCol = hitCol
                    If prevRClickRow <> vRow Or prevRClickCol <> hitCol Then
                        RefreshViewport False
                        RefreshFooter
                        If prevRClickRow <> vRow Then RaiseEvent Change
                    End If
                End If
            End If
            If Not inExistingSel Then
                ProcessCellSelection vRow, hitCol, False
                PaintCornerSelectAll
            End If
        End If
    End If
    '
    If vRow >= 0 And vRow < m_viewCount Then
        RaiseEvent CellClick(vRow, hitCol, Button, Shift)
        If Button = 2 And m_enableContextMenu Then
            Dim bodyHostX As Single
            bodyHostX = IIf(inFrozenPane, m_frozenBodyFrame.Left + rawX, m_bodyFrame.Left + rawX)
            OpenCellContextMenu vRow, hitCol, bodyHostX, m_bodyFrame.Top + viewportY
        End If
    End If
    If Button = 1 Then RaiseEvent Click
End Sub

Private Sub HandleBodyMouseMove(ByVal inFrozenPane As Boolean, ByVal Button As Integer, ByVal Shift As Integer, ByVal rawX As Single, ByVal viewportY As Single)
    If Not m_enabled Then Exit Sub
    Dim paneCode As Byte: paneCode = IIf(inFrozenPane, 1, 2)
    If Not m_isMouseDragging And (Button And 1) = 0 Then
        If m_lastHoverPane = paneCode And Abs(rawX - m_lastHoverX) < 0.35! And Abs(viewportY - m_lastHoverY) < 0.35! Then
            Exit Sub
        End If
    End If
    m_lastHoverPane = paneCode
    m_lastHoverX = rawX
    m_lastHoverY = viewportY
    '
    If m_inputState.Active Then CheckFocusLostAutoCommit
    If m_isSearchFocused Then SyncSearchFocusState
    ClearOpenPopupHovers
    SetHoverToolbarItem -1
    SetHoverFilterBtn -1
    SetHoverCorner False
    If m_fltDropOpen Then ClearFilterDropHover
    If m_isMouseDragging And (Button And 1) = 0 Then
        m_isMouseDragging = False
        m_dragInGutter = False
    End If
    If m_viewCount = 0 Then Exit Sub
    '
    If m_isMouseDragging And (Button And 1) <> 0 And Not m_locked Then
        Dim dragRow As Long: dragRow = HitTestDragViewRow(viewportY)
        If m_dragInGutter Then
            If dragRow >= 0 And dragRow <> m_activeViewRow Then
                If m_multiSelect = fmMultiSelectExtended Then
                    ProcessRowSelection dragRow, False, 1
                ElseIf m_multiSelect = fmMultiSelectSingle Then
                    ProcessRowSelection dragRow, True, 0
                End If
                PaintCornerSelectAll
            End If
        Else
            Dim dragCol As Long: dragCol = HitTestDragColumn(inFrozenPane, rawX)
            If dragRow >= 0 And dragCol >= 0 Then
                If m_multiSelect = fmMultiSelectSingle Then
                    If dragRow <> m_activeViewRow Or dragCol <> m_activeCol Then
                        ProcessCellSelection dragRow, dragCol, False
                    End If
                Else
                    If dragRow <> m_focusViewRow Or dragCol <> m_focusCol Then
                        ProcessCellSelection dragRow, dragCol, True
                    End If
                End If
            End If
        End If
        Exit Sub
    End If
    '
    Dim gutW As Single: gutW = GutterWidthPt()
    Dim inGutter As Boolean: inGutter = (inFrozenPane And gutW > 0! And rawX >= 0! And rawX < gutW)
    Dim vRow As Long: vRow = HitTestViewRow(viewportY)
    SetHoverGutterRow IIf(inGutter, vRow, -1)
    '
    If m_useHoverColor And vRow <> m_hoverViewRow Then
        SetHoverViewRow vRow
    End If
End Sub

Private Sub HandleBodyDblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Not m_enabled Or Not m_lastDownValidCell Then Exit Sub
    If m_activeViewRow < 0 Or m_activeViewRow >= m_viewCount Then Exit Sub
    Dim cancelEdit As Boolean
    RaiseEvent CellDblClick(m_activeViewRow, m_activeCol, cancelEdit)
    If Not cancelEdit And Not m_locked And m_activeCol >= 0 And m_activeCol < m_colCount Then
        If m_cols(m_activeCol).Editable Then
            If m_cols(m_activeCol).ColType = lbColCheckBox Then
                ToggleCheckBoxCell m_activeViewRow, m_activeCol
                Cancel = True
            ElseIf m_cols(m_activeCol).ColType = lbColColorSwatch Then
                OpenColorPickerForCell m_activeViewRow, m_activeCol, -1!, -1!
                Cancel = True
            Else
                BeginCellEdit m_activeViewRow, m_activeCol
                Cancel = True
            End If
        End If
    End If
End Sub

Private Sub SetHoverGutterRow(ByVal newGutterRow As Long)
    If m_hoverGutterRow = newGutterRow Then Exit Sub
    m_hoverGutterRow = newGutterRow
    UpdateGutterHoverOverlay m_renderedFirstRow, m_renderedLastRow, m_renderedTier2Top
End Sub

Private Sub ClearHoverRow()
    m_lastHoverPane = 0
    If m_hoverViewRow >= 0 Then SetHoverViewRow -1
End Sub

' O(1) flicker-free hover update: moves/hides ONLY the 1-2 global hover band controls (zero pool scan, zero ZOrder!)
Private Sub SetHoverViewRow(ByVal newHoverRow As Long)
    If m_hoverViewRow = newHoverRow Then Exit Sub
    m_hoverViewRow = newHoverRow
    UpdateHoverOverlay m_renderedFirstRow, m_renderedLastRow, m_renderedTier2Top
End Sub

'-------------------------------------------------------------------------------
' Selection State Machine: Contiguous 2D Cell Rectangle (Excel Anchor) + Row Gutter
'-------------------------------------------------------------------------------
Private Sub ProcessCellSelection(ByVal targetViewRow As Long, ByVal targetCol As Long, ByVal extendFromAnchor As Boolean)
    If targetViewRow < 0 Or targetViewRow >= m_viewCount Or m_locked Then Exit Sub
    If targetCol < 0 Or targetCol >= m_colCount Then Exit Sub
    If Not m_cols(targetCol).Visible Or m_cols(targetCol).Width <= 0! Then Exit Sub
    '
    Dim hadRowSel As Boolean: hadRowSel = Me.HasSelections
    If m_selectedSourceCount > 0 Then ClearAllSelectedFlags
    '
    Dim prevHadCell As Boolean: prevHadCell = m_hasCellSelection
    Dim prevR1 As Long: prevR1 = m_selRow1
    Dim prevR2 As Long: prevR2 = m_selRow2
    Dim prevC1 As Long: prevC1 = m_selCol1
    Dim prevC2 As Long: prevC2 = m_selCol2
    Dim prevActR As Long: prevActR = m_activeViewRow
    Dim prevActC As Long: prevActC = m_activeCol
    '
    If extendFromAnchor And m_multiSelect <> fmMultiSelectSingle Then
        If m_anchorViewRow < 0 Or m_anchorViewRow >= m_viewCount Then
            m_anchorViewRow = IIf(m_activeViewRow >= 0 And m_activeViewRow < m_viewCount, m_activeViewRow, targetViewRow)
        End If
        If Not IsVisibleCol(m_anchorCol) Then
            If IsVisibleCol(m_activeCol) Then
                m_anchorCol = m_activeCol
            Else
                m_anchorCol = targetCol
            End If
        End If
        ' Keep Anchor as Active Cell (exact Excel behavior!)
        m_activeViewRow = m_anchorViewRow
        m_activeCol = m_anchorCol
        m_focusViewRow = targetViewRow
        m_focusCol = targetCol
        m_hasCellSelection = True
        m_selRow1 = MinLng(m_anchorViewRow, m_focusViewRow)
        m_selRow2 = MaxLng(m_anchorViewRow, m_focusViewRow)
        m_selCol1 = MinLng(m_anchorCol, m_focusCol)
        m_selCol2 = MaxLng(m_anchorCol, m_focusCol)
        EnsureVisibleInternal targetViewRow, targetCol, False
    Else
        m_activeViewRow = targetViewRow
        m_activeCol = targetCol
        SetSingleCellRect targetViewRow, targetCol
        EnsureVisibleInternal targetViewRow, targetCol, False
    End If
    '
    RefreshViewport False
    RefreshFooter
    If hadRowSel Or Not prevHadCell _
        Or prevR1 <> m_selRow1 Or prevR2 <> m_selRow2 _
        Or prevC1 <> m_selCol1 Or prevC2 <> m_selCol2 _
        Or prevActR <> m_activeViewRow Or prevActC <> m_activeCol Then
        RaiseEvent Change
    End If
End Sub

Private Sub SelectRowsFromActiveSpan()
    If m_locked Or m_viewCount = 0 Then Exit Sub
    Dim r1 As Long, r2 As Long
    If Me.HasCellSelection Then
        r1 = m_selRow1
        r2 = m_selRow2
    ElseIf m_activeViewRow >= 0 And m_activeViewRow < m_viewCount Then
        r1 = m_activeViewRow
        r2 = m_activeViewRow
    Else
        Exit Sub
    End If
    If m_multiSelect = fmMultiSelectSingle Then
        r1 = m_activeViewRow
        r2 = m_activeViewRow
    End If
    '
    Dim prevFocus As Long: prevFocus = m_focusViewRow
    ClearCellSelectionState
    ClearAllSelectedFlags
    Dim v As Long
    For v = r1 To r2
        SetSourceRowSelected m_viewMap(v), True
    Next v
    If m_multiSelect <> fmMultiSelectSingle And prevFocus >= 0 And prevFocus < m_viewCount Then
        m_activeViewRow = prevFocus
    End If
    PaintCornerSelectAll
    RefreshViewport False
    RefreshFooter
    RaiseEvent Change
End Sub

Private Sub ProcessRowSelection(ByVal targetViewRow As Long, ByVal fromMouseClick As Boolean, ByVal shiftFlags As Integer)
    If targetViewRow < 0 Or targetViewRow >= m_viewCount Or m_locked Then Exit Sub
    '
    Dim shiftHeld As Boolean: shiftHeld = ((shiftFlags And 1) <> 0) Or IsShiftDown()
    Dim ctrlHeld As Boolean: ctrlHeld = ((shiftFlags And 2) <> 0) Or IsCtrlDown()
    Dim targetSrc As Long: targetSrc = m_viewMap(targetViewRow)
    Dim selectionChanged As Boolean
    '
    Select Case m_multiSelect
        Case fmMultiSelectSingle
            If m_activeViewRow <> targetViewRow Or Not m_selected(targetSrc) Then
                ClearAllSelectedFlags
                SetSourceRowSelected targetSrc, True
                m_activeViewRow = targetViewRow
                m_anchorViewRow = targetViewRow
                selectionChanged = True
            End If
        '
        Case fmMultiSelectMulti
            m_activeViewRow = targetViewRow
            If fromMouseClick Then
                SetSourceRowSelected targetSrc, Not m_selected(targetSrc)
                selectionChanged = True
            End If
        '
        Case fmMultiSelectExtended
            If shiftHeld Then
                If m_anchorViewRow < 0 Or m_anchorViewRow >= m_viewCount Then
                    m_anchorViewRow = IIf(m_activeViewRow >= 0, m_activeViewRow, targetViewRow)
                End If
                If Not ctrlHeld Then ClearAllSelectedFlags
                Dim rMin As Long: rMin = IIf(m_anchorViewRow < targetViewRow, m_anchorViewRow, targetViewRow)
                Dim rMax As Long: rMax = IIf(m_anchorViewRow > targetViewRow, m_anchorViewRow, targetViewRow)
                Dim v As Long
                For v = rMin To rMax
                    SetSourceRowSelected m_viewMap(v), True
                Next v
                m_activeViewRow = targetViewRow
                selectionChanged = True
            ElseIf ctrlHeld And fromMouseClick Then
                SetSourceRowSelected targetSrc, Not m_selected(targetSrc)
                m_activeViewRow = targetViewRow
                m_anchorViewRow = targetViewRow
                selectionChanged = True
            Else
                ClearAllSelectedFlags
                SetSourceRowSelected targetSrc, True
                m_activeViewRow = targetViewRow
                m_anchorViewRow = targetViewRow
                selectionChanged = True
            End If
    End Select
    '
    EnsureVisibleInternal targetViewRow, -1, False
    RefreshViewport False
    RefreshFooter
    If selectionChanged Then RaiseEvent Change
End Sub

'-------------------------------------------------------------------------------
' Keyboard Navigation, Direct-Type Entry & Shortcuts (via m_focusSink & m_hostFrame)
'-------------------------------------------------------------------------------
Private Sub m_hostFrame_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyNavigation KeyCode, Shift
End Sub

Private Sub m_hostFrame_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    HandleGridKeyPress KeyAscii
End Sub

Private Sub m_hostFrame_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    SyncSearchFocusState
    RaiseEvent KeyUp(KeyCode, Shift)
End Sub

Private Sub m_hostFrame_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    Me.SetFocus
End Sub

Private Sub m_hostFrame_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_inputState.Active Then CheckFocusLostAutoCommit
    SyncSearchFocusState
    ClearOpenPopupHovers
    ClearHoverRow
    SetHoverGutterRow -1
    SetHoverCorner False
    SetHoverToolbarItem -1
    SetHoverFilterBtn -1
End Sub

' Fallback auto-commit if focus moved to an external control when Frame_Exit wasn't wired
Private Sub CheckFocusLostAutoCommit()
    If m_openingInputBox Then Exit Sub
    If Not m_inputState.Active Or m_inputBox Is Nothing Or m_inputParent Is Nothing Then Exit Sub
    On Error GoTo FocusCheckDone
    If Not (m_hostFrame.Parent.ActiveControl Is m_hostFrame) Then
        CancelActiveInput True
        Exit Sub
    End If
    If m_fltDropOpen And m_fltDropMode = dpmPickList Then
        If m_hostFrame.ActiveControl Is m_fltDropListFrame Then Exit Sub
    End If
    If Not (m_hostFrame.ActiveControl Is m_inputParent) Then
        CancelActiveInput True
        Exit Sub
    End If
    If Not (m_inputParent.ActiveControl Is m_inputBox) Then
        CancelActiveInput True
    End If
FocusCheckDone:
    Err.Clear
End Sub

Private Sub m_focusSink_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyNavigation KeyCode, Shift
End Sub

Private Sub m_focusSink_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    HandleGridKeyPress KeyAscii
End Sub

Private Sub m_focusSink_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    SyncSearchFocusState
    RaiseEvent KeyUp(KeyCode, Shift)
End Sub

' Starts Excel-style direct cell editing when typing any printable character (keeping multi-cell range intact!)
Private Sub HandleGridKeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Dim chCode As Long: chCode = KeyAscii.Value
    If Not m_focusSink Is Nothing Then
        If LenB(m_focusSink.Value) > 0 Then m_focusSink.Value = vbNullString
    End If
    KeyAscii.Value = 0
    '
    If Not m_enabled Or m_locked Or m_fltDropOpen Or m_ctxMenuOpen Or m_clrPickOpen Or m_inputState.Active Then Exit Sub
    If IsCtrlDown() Then Exit Sub
    If (chCode >= 0 And chCode <= 32) Then Exit Sub
    If m_viewCount <= 0 Or m_activeViewRow < 0 Or m_activeViewRow >= m_viewCount Then Exit Sub
    If m_activeCol < 0 Or m_activeCol >= m_colCount Then Exit Sub
    If Not m_cols(m_activeCol).Visible Or Not m_cols(m_activeCol).Editable Then Exit Sub
    If m_cols(m_activeCol).ColType = lbColCheckBox Or m_cols(m_activeCol).ColType = lbColColorSwatch Then Exit Sub
    '
    BeginCellEditWithSeed m_activeViewRow, m_activeCol, ChrW$(chCode), False
End Sub

Private Sub HandleKeyNavigation(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    RaiseEvent KeyDown(KeyCode, Shift)
    If Not m_enabled Or KeyCode.Value = 0 Then Exit Sub
    '
    If m_clrPickOpen Then
        Select Case KeyCode.Value
            Case vbKeyShift, vbKeyControl, vbKeyMenu
                Exit Sub
            Case vbKeyEscape
                CloseColorPicker
                Me.SetFocus
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyReturn
                CommitCustomHexColor
                KeyCode.Value = 0
                Exit Sub
        End Select
        CloseColorPicker
        KeyCode.Value = 0
        Exit Sub
    End If
    '
    If m_ctxMenuOpen Then
        Select Case KeyCode.Value
            Case vbKeyShift, vbKeyControl, vbKeyMenu
                Exit Sub
            Case vbKeyEscape
                CloseContextMenu
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyDown
                If m_ctxItemCount > 0 Then
                    SetContextMenuHoverIdx IIf(m_ctxHoverIdx < 0, 0, (m_ctxHoverIdx + 1) Mod m_ctxItemCount)
                End If
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyUp
                If m_ctxItemCount > 0 Then
                    SetContextMenuHoverIdx IIf(m_ctxHoverIdx <= 0, m_ctxItemCount - 1, m_ctxHoverIdx - 1)
                End If
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyReturn, vbKeySpace
                If m_ctxHoverIdx >= 0 And m_ctxHoverIdx < m_ctxItemCount Then
                    ExecuteContextMenuItem m_ctxHoverIdx
                Else
                    CloseContextMenu
                End If
                KeyCode.Value = 0
                Exit Sub
        End Select
        CloseContextMenu
        KeyCode.Value = 0
        Exit Sub
    End If
    '
    If m_fltDropOpen And m_fltDropMode <> dpmPickList Then
        Select Case KeyCode.Value
            Case vbKeyShift, vbKeyControl, vbKeyMenu
                Exit Sub
            Case vbKeyEscape
                If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu Else CloseFilterDropdown
                Me.SetFocus
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyReturn
                If m_fltOpMenuTarget <> 0 Then
                    CloseFilterOpMenu
                ElseIf m_fltDropMode = dpmColChooser Then
                    ApplyColumnChooser False
                Else
                    ApplyFilterDropdown
                End If
                KeyCode.Value = 0
                Exit Sub
        End Select
        CloseFilterDropdown
        Me.SetFocus
        KeyCode.Value = 0
        Exit Sub
    End If
    '
    Dim shiftHeld As Boolean: shiftHeld = ((Shift And 1) <> 0) Or IsShiftDown()
    Dim ctrlHeld As Boolean: ctrlHeld = ((Shift And 2) <> 0) Or IsCtrlDown()
    If ctrlHeld Then
        Select Case KeyCode.Value
            Case vbKeyA
                SelectAll
                PaintCornerSelectAll
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyC
                CopySelectionToClipboard IncludeHeaders:=(Not Me.HasCellSelection)
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyV
                PasteFromClipboard
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyZ
                If shiftHeld Then Redo Else Undo
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyY
                Redo
                KeyCode.Value = 0
                Exit Sub
            Case vbKeyF
                FocusSearch
                KeyCode.Value = 0
                Exit Sub
        End Select
    ElseIf shiftHeld And KeyCode.Value = vbKeyInsert Then
        PasteFromClipboard
        KeyCode.Value = 0
        Exit Sub
    ElseIf ((Shift And 4) <> 0) And KeyCode.Value = vbKeyDown Then
        If Not m_locked And m_activeViewRow >= 0 And m_activeViewRow < m_viewCount And m_activeCol >= 0 And m_activeCol < m_colCount Then
            If m_cols(m_activeCol).Visible And m_cols(m_activeCol).Editable And m_cols(m_activeCol).HasPickList Then
                BeginCellEdit m_activeViewRow, m_activeCol
                KeyCode.Value = 0
                Exit Sub
            End If
        End If
    ElseIf (KeyCode.Value = 93) Or (shiftHeld And KeyCode.Value = vbKeyF10) Then
        If m_enableContextMenu And m_viewCount > 0 And m_activeViewRow >= 0 And m_activeViewRow < m_viewCount Then
            Dim kbCol As Long
            If IsVisibleCol(m_activeCol) Then kbCol = m_activeCol Else kbCol = FirstVisibleColumn()
            If kbCol >= 0 Then
                EnsureVisible m_activeViewRow, kbCol
                Dim kbHostX As Single
                kbHostX = IIf(m_cols(kbCol).IsFrozen, m_frozenBodyFrame.Left + m_cols(kbCol).Left + 8!, m_bodyFrame.Left + m_cols(kbCol).Left - m_bodyFrame.ScrollLeft + 8!)
                Dim kbRowTop As Single: kbRowTop = RowTopInViewport(m_activeViewRow, MaxLng(0, m_topViewRow), SnapY(m_bodyFrame.ScrollTop))
                OpenCellContextMenu m_activeViewRow, kbCol, kbHostX, m_bodyFrame.Top + (kbRowTop - m_bodyFrame.ScrollTop) + m_rowHeight
                KeyCode.Value = 0
                Exit Sub
            End If
        End If
    End If
    '
    If KeyCode.Value = vbKeyEscape And HasAnyFilter() Then
        ClearFilters
        KeyCode.Value = 0
        Exit Sub
    End If
    If m_viewCount = 0 Then Exit Sub
    '
    Dim pageStep As Long: pageStep = MaxLng(1, FullVisibleRows() - 1)
    Dim baseRow As Long
    If shiftHeld And m_hasCellSelection And m_focusViewRow >= 0 And m_focusViewRow < m_viewCount Then
        baseRow = m_focusViewRow
    Else
        baseRow = m_activeViewRow
    End If
    Dim curCol As Long: curCol = -1
    If shiftHeld And m_hasCellSelection And m_focusCol >= 0 And m_focusCol < m_colCount Then
        If m_cols(m_focusCol).Visible And m_cols(m_focusCol).Width > 0! Then curCol = m_focusCol
    End If
    If curCol < 0 And m_activeCol >= 0 And m_activeCol < m_colCount Then
        If m_cols(m_activeCol).Visible And m_cols(m_activeCol).Width > 0! Then curCol = m_activeCol
    End If
    If curCol < 0 Then curCol = FirstVisibleColumn()
    Dim inFullRowMode As Boolean: inFullRowMode = ((Not m_hasCellSelection And Me.HasSelections) Or curCol < 0)
    Dim useRowNav As Boolean: useRowNav = ((inFullRowMode And shiftHeld) Or curCol < 0)
    Dim nextRow As Long
    '
    Select Case KeyCode.Value
        Case vbKeyDown
            nextRow = IIf(baseRow < 0, 0, MinLng(m_viewCount - 1, baseRow + 1))
            If useRowNav Then
                ProcessRowSelection nextRow, False, Shift
            Else
                ProcessCellSelection nextRow, curCol, shiftHeld
            End If
            PaintCornerSelectAll
            KeyCode.Value = 0
        '
        Case vbKeyUp
            nextRow = IIf(baseRow < 0, 0, MaxLng(0, baseRow - 1))
            If useRowNav Then
                ProcessRowSelection nextRow, False, Shift
            Else
                ProcessCellSelection nextRow, curCol, shiftHeld
            End If
            PaintCornerSelectAll
            KeyCode.Value = 0
        '
        Case vbKeyPageDown
            nextRow = IIf(baseRow < 0, 0, MinLng(m_viewCount - 1, baseRow + pageStep))
            If useRowNav Then
                ProcessRowSelection nextRow, False, Shift
            Else
                ProcessCellSelection nextRow, curCol, shiftHeld
            End If
            PaintCornerSelectAll
            KeyCode.Value = 0
        '
        Case vbKeyPageUp
            nextRow = IIf(baseRow < 0, 0, MaxLng(0, baseRow - pageStep))
            If useRowNav Then
                ProcessRowSelection nextRow, False, Shift
            Else
                ProcessCellSelection nextRow, curCol, shiftHeld
            End If
            PaintCornerSelectAll
            KeyCode.Value = 0
        '
        Case vbKeyHome
            If useRowNav Then
                ProcessRowSelection 0, False, Shift
            Else
                ProcessCellSelection 0, curCol, shiftHeld
            End If
            PaintCornerSelectAll
            KeyCode.Value = 0
        '
        Case vbKeyEnd
            If useRowNav Then
                ProcessRowSelection m_viewCount - 1, False, Shift
            Else
                ProcessCellSelection m_viewCount - 1, curCol, shiftHeld
            End If
            PaintCornerSelectAll
            KeyCode.Value = 0
        '
        Case vbKeyRight
            MoveActiveColumn 1, shiftHeld
            PaintCornerSelectAll
            KeyCode.Value = 0
        '
        Case vbKeyLeft
            MoveActiveColumn -1, shiftHeld
            PaintCornerSelectAll
            KeyCode.Value = 0
        '
        Case vbKeySpace
            If Not m_locked And m_activeViewRow >= 0 Then
                If shiftHeld Then
                    SelectRowsFromActiveSpan
                    KeyCode.Value = 0
                    Exit Sub
                End If
                If ToggleSelectedCheckBoxes() Then
                    KeyCode.Value = 0
                    Exit Sub
                End If
                If m_multiSelect = fmMultiSelectMulti And Not m_hasCellSelection Then
                    ProcessRowSelection m_activeViewRow, True, 0
                    KeyCode.Value = 0
                End If
            End If
        '
        Case vbKeyDelete
            If Not m_locked Then
                ClearSelectedEditableCells
                KeyCode.Value = 0
            End If
        '
        Case vbKeyBack
            If Not m_locked And m_activeViewRow >= 0 And IsVisibleCol(m_activeCol) Then
                If m_cols(m_activeCol).Editable Then
                    If m_cols(m_activeCol).ColType <> lbColCheckBox And m_cols(m_activeCol).ColType <> lbColColorSwatch Then
                        BeginCellEditWithSeed m_activeViewRow, m_activeCol, vbNullString, False
                        KeyCode.Value = 0
                    End If
                End If
            End If
        '
        Case vbKeyF2
            If Not m_locked And m_activeViewRow >= 0 And IsVisibleCol(m_activeCol) Then
                If m_cols(m_activeCol).Editable Then
                    If m_cols(m_activeCol).ColType = lbColColorSwatch Then
                        OpenColorPickerForCell m_activeViewRow, m_activeCol, -1!, -1!
                        KeyCode.Value = 0
                    ElseIf m_cols(m_activeCol).ColType <> lbColCheckBox Then
                        BeginCellEdit m_activeViewRow, m_activeCol
                        KeyCode.Value = 0
                    End If
                End If
            End If
        '
        Case vbKeyEscape
            If HasAnyFilter() Then
                ClearFilters
                KeyCode.Value = 0
            End If
    End Select
End Sub

Private Sub MoveActiveColumn(ByVal stepDir As Long, Optional ByVal extendRange As Boolean = False)
    If m_activeViewRow < 0 And m_viewCount > 0 Then
        Dim fvCol As Long: fvCol = FirstVisibleColumn()
        If fvCol >= 0 Then ProcessCellSelection 0, fvCol, False
        Exit Sub
    End If
    Dim startCol As Long
    If extendRange And m_hasCellSelection And m_focusCol >= 0 And m_focusCol < m_colCount Then
        startCol = m_focusCol
    Else
        startCol = m_activeCol
    End If
    Dim targetRow As Long
    If extendRange And m_hasCellSelection And m_focusViewRow >= 0 And m_focusViewRow < m_viewCount Then
        targetRow = m_focusViewRow
    Else
        targetRow = m_activeViewRow
    End If
    '
    Dim c As Long: c = startCol + stepDir
    Do While c >= 0 And c < m_colCount
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            ProcessCellSelection targetRow, c, extendRange
            Exit Sub
        End If
        c = c + stepDir
    Loop
End Sub

'-------------------------------------------------------------------------------
' Quadrant-Hosted Floating InputBox (Inline Cell Editing & Ctrl+Enter Multi-Cell Fill)
' Hosted directly inside the active quadrant Frame so child Frame HWNDs never occlude it!
'-------------------------------------------------------------------------------
Private Sub OpenInputBoxInFrame(ByVal targetFrame As MSForms.Frame _
                              , ByVal leftPt As Single _
                              , ByVal topPt As Single _
                              , ByVal widthPt As Single _
                              , ByVal heightPt As Single _
                              , ByVal alignVal As MSForms.fmTextAlign _
                              , ByRef initialText As String _
                              , ByVal selectAllText As Boolean)
    SetSearchFocused False
    DestroyInputBox
    Set m_inputParent = targetFrame
    Set m_inputBox = targetFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "ActiveInput", False)
    With m_inputBox
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = m_selectionColor
        .SpecialEffect = fmSpecialEffectFlat
        .SelectionMargin = False
        .BackColor = RGB(255, 255, 255)
        .ForeColor = m_foreColor
        .TabStop = False
        .TextAlign = alignVal
        SyncTextBoxFont m_inputBox
        Dim minX As Single: minX = targetFrame.ScrollLeft
        Dim inW As Single: inW = MaxSng(16!, targetFrame.InsideWidth)
        Dim clampedLeft As Single: clampedLeft = MaxSng(minX, leftPt)
        Dim availW As Single: availW = MaxSng(16!, (minX + inW) - clampedLeft)
        Dim clampedW As Single: clampedW = MaxSng(16!, MinSng(widthPt, availW))
        Dim boxH As Single: boxH = MaxSng(SnapY(m_measuredTextHeight + 5.25!), heightPt)
        Dim minY As Single: minY = targetFrame.ScrollTop
        Dim inH As Single: inH = targetFrame.InsideHeight
        Dim clampedTop As Single: clampedTop = topPt
        If inH >= boxH Then
            clampedTop = ClampSng(clampedTop, minY, minY + inH - boxH)
        ElseIf clampedTop < minY Then
            clampedTop = minY
        End If
        .Move SnapX(clampedLeft), SnapY(clampedTop), SnapX(clampedW), boxH
        m_suppressInputChange = True
        .Value = initialText
        m_suppressInputChange = False
        If selectAllText Then
            .SelStart = 0
            .SelLength = Len(initialText)
        Else
            .SelStart = Len(initialText)
            .SelLength = 0
        End If
        .Visible = True
        .ZOrder 0
        m_openingInputBox = True
        On Error Resume Next
        targetFrame.SetFocus
        .SetFocus
        On Error GoTo 0
        m_openingInputBox = False
    End With
End Sub

Private Sub DestroyInputBox()
    If m_fltDropOpen And m_fltDropMode = dpmPickList Then CloseFilterDropdown
    If Not m_inputBox Is Nothing Then
        On Error Resume Next
        m_inputBox.Visible = False
        If Not m_inputParent Is Nothing Then
            m_inputParent.Controls.Remove m_inputBox.Name
        End If
        On Error GoTo 0
    End If
    Set m_inputBox = Nothing
    Set m_inputParent = Nothing
End Sub

Private Sub BeginCellEdit(ByVal ViewRow As Long, ByVal Col As Long)
    If ViewRow < 0 Or ViewRow >= m_viewCount Or Col < 0 Or Col >= m_colCount Then Exit Sub
    Dim srcRow As Long: srcRow = m_viewMap(ViewRow)
    Dim initText As String
    If IsError(m_data(Col, srcRow)) Then
        initText = FormatErrorVariant(m_data(Col, srcRow))
    ElseIf m_cols(Col).ColType = lbColColorBadge Then
        Dim dummyC As Long, dummyH As Boolean
        ParseBadgeValue m_data(Col, srcRow), False, 0, dummyC, initText, dummyH
    Else
        initText = CStr(m_data(Col, srcRow) & vbNullString)
    End If
    BeginCellEditWithSeed ViewRow, Col, initText, True
End Sub

Private Sub BeginCellEditWithSeed(ByVal ViewRow As Long _
                                , ByVal Col As Long _
                                , ByRef seedText As String _
                                , ByVal selectAllText As Boolean)
    If ViewRow < 0 Or ViewRow >= m_viewCount Or Col < 0 Or Col >= m_colCount Then Exit Sub
    CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    EnsureVisible ViewRow, Col
    '
    Dim hostPane As MSForms.Frame
    Set hostPane = IIf(m_cols(Col).IsFrozen, m_frozenBodyFrame, m_bodyFrame)
    '
    Dim cellTopInPane As Single
    If Not m_scaledScrollMode Then
        cellTopInPane = SnapY(CSng(ViewRow) * m_rowHeight)
    Else
        cellTopInPane = SnapY(SnapY(m_bodyFrame.ScrollTop) + CSng(ViewRow - m_topViewRow) * m_rowHeight)
    End If
    '
    m_inputState.Active = True
    m_inputState.ViewRow = ViewRow
    m_inputState.SourceRow = m_viewMap(ViewRow)
    m_inputState.Col = Col
    HideActiveCellOutlines
    '
    OpenInputBoxInFrame hostPane, m_cols(Col).Left, cellTopInPane _
        , m_cols(Col).Width, m_rowHeight, m_cols(Col).Align, seedText, selectAllText
    If m_cols(Col).HasPickList And m_cols(Col).PickListCount > 0 Then
        OpenPickListPopup ViewRow, Col, seedText, selectAllText
    End If
End Sub

Private Sub CancelActiveInput(ByVal CommitChanges As Boolean)
    CommitActiveInput CommitChanges, False
End Sub

Private Sub CommitActiveInput(ByVal CommitChanges As Boolean, ByVal FillSelectedRange As Boolean)
    If Not m_inputState.Active Then Exit Sub
    Dim st As InputModeState: st = m_inputState
    Dim typedText As String
    If Not m_inputBox Is Nothing Then typedText = m_inputBox.Value
    '
    m_inputState.Active = False
    DestroyInputBox
    '
    If Not CommitChanges Then
        RefreshViewport False
        Exit Sub
    End If
    If st.SourceRow < 0 Or st.SourceRow >= m_totalRows Then
        RefreshViewport False
        Exit Sub
    End If
    '
    If FillSelectedRange Then
        ApplyMultiCellEdit st, typedText
        Exit Sub
    End If
    '
    Dim oldVal As Variant: oldVal = m_data(st.Col, st.SourceRow)
    Dim rejSingle As Boolean
    Dim newVal As Variant: newVal = CoercePasteOrTypedForCell(typedText, st.Col, oldVal, st.Col, st.SourceRow, rejSingle)
    If rejSingle Or VariantsEqual(oldVal, newVal) Then
        If rejSingle Then Beep
        RefreshViewport False
        Exit Sub
    End If
    '
    Dim cancelChange As Boolean
    RaiseEvent CellValueChanged(st.SourceRow, st.Col, oldVal, newVal, cancelChange)
    If Not cancelChange And Not VariantsEqual(oldVal, newVal) Then
        Dim prevBoundSingle As Variant
        If m_updateDepth = 0 Then prevBoundSingle = Me.Value
        BeginUndoBatch st.SourceRow, st.Col
        RecordUndoCell st.SourceRow, st.Col, oldVal, newVal
        CommitUndoBatch
        Dim prevViewSingle As Long: prevViewSingle = m_viewCount
        m_data(st.Col, st.SourceRow) = newVal
        m_cols(st.Col).StatsValid = False
        InvalidateCellDisplayAndSearch st.SourceRow, st.Col
        Dim rebuildSingle As Boolean: rebuildSingle = NeedsProjectionRebuildForCol(st.Col)
        InvalidatePoolBindings
        RequestRefresh DataChanged:=rebuildSingle, LayoutChanged:=rebuildSingle
        If rebuildSingle Then
            If m_updateDepth = 0 Then
                RestoreActiveSourceRow st.SourceRow
                If m_viewCount <> prevViewSingle Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
            Else
                m_dirtyFilterEvent = True
            End If
        End If
        If m_updateDepth = 0 Then
            If Not VariantsEqual(prevBoundSingle, Me.Value) Then RaiseEvent Change
        End If
    Else
        RefreshViewport False
    End If
End Sub

Private Function MatchColumnPickListItem(ByVal colIdx As Long, ByRef rawText As String, ByRef outMatched As String) As Boolean
    Dim trimmed As String: trimmed = Trim$(rawText)
    If LenB(trimmed) = 0 Then
        outMatched = vbNullString
        MatchColumnPickListItem = True
        Exit Function
    End If
    Dim i As Long
    For i = 0 To m_cols(colIdx).PickListCount - 1
        If StrComp(m_cols(colIdx).PickListItems(i), trimmed, vbTextCompare) = 0 Then
            outMatched = m_cols(colIdx).PickListItems(i)
            MatchColumnPickListItem = True
            Exit Function
        End If
    Next i
End Function

Private Function CoercePasteOrTypedForCell(ByRef typedText As String _
                                         , ByVal colIdx As Long _
                                         , ByRef existingVal As Variant _
                                         , ByVal anchorCol As Long _
                                         , ByVal anchorSrcRow As Long _
                                         , ByRef outRejected As Boolean) As Variant
    outRejected = False
    Dim effectiveText As String: effectiveText = typedText
    '
    If m_cols(colIdx).ColType = lbColCheckBox Then
        Dim lowTxt As String: lowTxt = LCase$(Trim$(effectiveText))
        If LenB(lowTxt) = 0 Or lowTxt = "false" Or lowTxt = "0" Or lowTxt = "no" Or lowTxt = "unchecked" Then
            CoercePasteOrTypedForCell = False
        ElseIf lowTxt = "true" Or lowTxt = "1" Or lowTxt = "-1" Or lowTxt = "yes" Or lowTxt = "checked" Or lowTxt = "x" Then
            CoercePasteOrTypedForCell = True
        ElseIf AscW(Left$(Trim$(effectiveText), 1)) = UNICODE_HEAVY_CHECK Then
            CoercePasteOrTypedForCell = True
        Else
            outRejected = True
        End If
        Exit Function
    End If
    '
    If m_cols(colIdx).HasPickList Then
        Dim matchedItem As String
        If m_cols(colIdx).ColType = lbColColorBadge Then
            Dim pBar As Long: pBar = InStr(1, effectiveText, "|", vbBinaryCompare)
            Dim checkPart As String, dummyPreClr As Long, hasColorPrefix As Boolean
            If pBar > 1 Then
                hasColorPrefix = TryParseValidColorLong(Left$(effectiveText, pBar - 1), dummyPreClr)
            End If
            If hasColorPrefix Then
                checkPart = Mid$(effectiveText, pBar + 1)
                If MatchColumnPickListItem(colIdx, checkPart, matchedItem) Then
                    effectiveText = CStr(dummyPreClr) & "|" & matchedItem
                ElseIf m_cols(colIdx).PickListStrict Then
                    outRejected = True
                    Exit Function
                End If
            ElseIf MatchColumnPickListItem(colIdx, effectiveText, matchedItem) Then
                effectiveText = matchedItem
            ElseIf m_cols(colIdx).PickListStrict Then
                outRejected = True
                Exit Function
            End If
        ElseIf MatchColumnPickListItem(colIdx, effectiveText, matchedItem) Then
            effectiveText = matchedItem
        ElseIf m_cols(colIdx).PickListStrict Then
            outRejected = True
            Exit Function
        End If
    End If
    '
    CoercePasteOrTypedForCell = CoerceTypedForCell(effectiveText, colIdx, existingVal, anchorCol, anchorSrcRow)
End Function

Private Function CoerceTypedForCell(ByRef typedText As String _
                                  , ByVal colIdx As Long _
                                  , ByRef existingVal As Variant _
                                  , ByVal anchorCol As Long _
                                  , ByVal anchorSrcRow As Long) As Variant
    If m_cols(colIdx).ColType = lbColColorBadge Then
        Dim pipePos As Long: pipePos = InStr(1, typedText, "|", vbBinaryCompare)
        Dim parsedPreClr As Long
        If pipePos > 1 Then
            If TryParseValidColorLong(Left$(typedText, pipePos - 1), parsedPreClr) Then
                CoerceTypedForCell = CStr(parsedPreClr) & "|" & Mid$(typedText, pipePos + 1)
                Exit Function
            End If
        End If
        Dim badgeC As Long, badgeTxt As String, hasSw As Boolean
        ParseBadgeValue existingVal, False, 0, badgeC, badgeTxt, hasSw
        If Not hasSw And colIdx = anchorCol And anchorSrcRow >= 0 And anchorSrcRow < m_totalRows Then
            Dim ancC As Long, ancTxt As String, ancSw As Boolean
            ParseBadgeValue m_data(anchorCol, anchorSrcRow), False, 0, ancC, ancTxt, ancSw
            If ancSw Then
                hasSw = True
                badgeC = ancC
            End If
        End If
        If LenB(typedText) = 0 Then
            If IsEmpty(existingVal) Then CoerceTypedForCell = Empty Else CoerceTypedForCell = vbNullString
        Else
            CoerceTypedForCell = IIf(hasSw, CStr(badgeC) & "|" & typedText, typedText)
        End If
    Else
        CoerceTypedForCell = CoerceEditedValue(typedText, existingVal, m_cols(colIdx).NumberFormat)
    End If
End Function

Private Function NeedsProjectionRebuildForCol(ByVal colIdx As Long) As Boolean
    If LenB(Trim$(m_globalFilter)) > 0 Then
        If m_cols(colIdx).Visible And m_cols(colIdx).ColType <> lbColCheckBox And m_cols(colIdx).ColType <> lbColColorSwatch Then
            NeedsProjectionRebuildForCol = True
            Exit Function
        End If
    End If
    If IsColumnFiltered(colIdx) Then
        NeedsProjectionRebuildForCol = True
    ElseIf GetColumnSortDirection(colIdx) <> lbSortNone Then
        NeedsProjectionRebuildForCol = True
    End If
End Function

Private Sub ApplyMultiCellEdit(ByRef st As InputModeState, ByRef typedText As String)
    Dim anyChanged As Boolean, needsProjRebuild As Boolean
    Dim v As Long, c As Long, srcR As Long
    Dim oldVal As Variant, newVal As Variant, cancelCell As Boolean, rejCell As Boolean
    Dim prevBoundMulti As Variant
    If m_updateDepth = 0 Then prevBoundMulti = Me.Value
    BeginUndoBatch st.SourceRow, st.Col
    '
    If Me.HasCellSelection Then
        Dim colEditOk() As Boolean, colReb() As Boolean
        ReDim colEditOk(m_selCol1 To m_selCol2)
        ReDim colReb(m_selCol1 To m_selCol2)
        For c = m_selCol1 To m_selCol2
            If m_cols(c).Visible And m_cols(c).Width > 0! And m_cols(c).Editable Then
                If m_cols(c).ColType <> lbColCheckBox And m_cols(c).ColType <> lbColColorSwatch Then
                    colEditOk(c) = True
                    colReb(c) = NeedsProjectionRebuildForCol(c)
                End If
            End If
        Next c
        For v = m_selRow1 To m_selRow2
            srcR = m_viewMap(v)
            For c = m_selCol1 To m_selCol2
                If colEditOk(c) Then
                    oldVal = m_data(c, srcR)
                    rejCell = False
                    newVal = CoercePasteOrTypedForCell(typedText, c, oldVal, st.Col, st.SourceRow, rejCell)
                    If Not rejCell And Not VariantsEqual(oldVal, newVal) Then
                        cancelCell = False
                        RaiseEvent CellValueChanged(srcR, c, oldVal, newVal, cancelCell)
                        If Not cancelCell And Not VariantsEqual(oldVal, newVal) Then
                            RecordUndoCell srcR, c, oldVal, newVal
                            m_data(c, srcR) = newVal
                            m_cols(c).StatsValid = False
                            InvalidateCellDisplayAndSearch srcR, c
                            anyChanged = True
                            If colReb(c) Then needsProjRebuild = True
                        End If
                    End If
                End If
            Next c
        Next v
    ElseIf Me.SelectionCount > 0 And IsVisibleCol(st.Col) And m_cols(st.Col).Editable Then
        If m_cols(st.Col).ColType <> lbColCheckBox And m_cols(st.Col).ColType <> lbColColorSwatch Then
            Dim singleReb As Boolean: singleReb = NeedsProjectionRebuildForCol(st.Col)
            For v = 0 To m_viewCount - 1
                srcR = m_viewMap(v)
                If m_selected(srcR) Then
                    oldVal = m_data(st.Col, srcR)
                    rejCell = False
                    newVal = CoercePasteOrTypedForCell(typedText, st.Col, oldVal, st.Col, st.SourceRow, rejCell)
                    If Not rejCell And Not VariantsEqual(oldVal, newVal) Then
                        cancelCell = False
                        RaiseEvent CellValueChanged(srcR, st.Col, oldVal, newVal, cancelCell)
                        If Not cancelCell And Not VariantsEqual(oldVal, newVal) Then
                            RecordUndoCell srcR, st.Col, oldVal, newVal
                            m_data(st.Col, srcR) = newVal
                            m_cols(st.Col).StatsValid = False
                            InvalidateCellDisplayAndSearch srcR, st.Col
                            anyChanged = True
                            If singleReb Then needsProjRebuild = True
                        End If
                    End If
                End If
            Next v
        End If
    Else
        ' Single fallback
        If IsVisibleCol(st.Col) And m_cols(st.Col).Editable And m_cols(st.Col).ColType <> lbColCheckBox And m_cols(st.Col).ColType <> lbColColorSwatch Then
            oldVal = m_data(st.Col, st.SourceRow)
            rejCell = False
            newVal = CoercePasteOrTypedForCell(typedText, st.Col, oldVal, st.Col, st.SourceRow, rejCell)
            If Not rejCell And Not VariantsEqual(oldVal, newVal) Then
                cancelCell = False
                RaiseEvent CellValueChanged(st.SourceRow, st.Col, oldVal, newVal, cancelCell)
                If Not cancelCell And Not VariantsEqual(oldVal, newVal) Then
                    RecordUndoCell st.SourceRow, st.Col, oldVal, newVal
                    m_data(st.Col, st.SourceRow) = newVal
                    m_cols(st.Col).StatsValid = False
                    InvalidateCellDisplayAndSearch st.SourceRow, st.Col
                    anyChanged = True
                    If NeedsProjectionRebuildForCol(st.Col) Then needsProjRebuild = True
                End If
            End If
        End If
    End If
    '
    CommitUndoBatch
    '
    If anyChanged Then
        Dim prevViewMulti As Long: prevViewMulti = m_viewCount
        InvalidatePoolBindings
        RequestRefresh DataChanged:=needsProjRebuild, LayoutChanged:=needsProjRebuild
        If needsProjRebuild Then
            If m_updateDepth = 0 Then
                RestoreActiveSourceRow st.SourceRow
                If m_viewCount <> prevViewMulti Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
            Else
                m_dirtyFilterEvent = True
            End If
        End If
        If m_updateDepth = 0 Then
            If Not VariantsEqual(prevBoundMulti, Me.Value) Then RaiseEvent Change
        End If
    Else
        RefreshViewport False
    End If
End Sub

Private Sub m_inputBox_Change()
    If m_suppressInputChange Or Not m_inputState.Active Or m_inputBox Is Nothing Then Exit Sub
    Dim curCol As Long: curCol = m_inputState.Col
    If curCol >= 0 And curCol < m_colCount Then
        If m_cols(curCol).HasPickList And m_cols(curCol).PickListCount > 0 Then
            m_pickUserNavigated = False
            If Not (m_fltDropOpen And m_fltDropMode = dpmPickList) Then
                OpenPickListPopup m_inputState.ViewRow, curCol, m_inputBox.Value, False
            Else
                FilterPickListPopup m_inputBox.Value, False
            End If
        End If
    End If
End Sub

Private Sub ApplySelectedPickListItemIfNeeded(ByVal curCol As Long)
    If curCol < 0 Or curCol >= m_colCount Or m_inputBox Is Nothing Then Exit Sub
    If Not (m_cols(curCol).HasPickList And m_cols(curCol).PickListCount > 0) Then Exit Sub
    If m_fltDropOpen And m_fltDropMode = dpmPickList Then
        If m_pickSelVisIdx >= 0 And m_pickSelVisIdx < m_fltDropVisCount Then
            If m_pickUserNavigated Or m_cols(curCol).PickListStrict Then
                m_suppressInputChange = True
                m_inputBox.Value = m_fltDropLabels(m_fltDropVisMap(m_pickSelVisIdx))
                m_suppressInputChange = False
            End If
        End If
    End If
End Sub

Private Sub m_inputBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not m_inputState.Active Then Exit Sub
    Dim curCol As Long: curCol = m_inputState.Col
    Dim hasPick As Boolean
    If curCol >= 0 And curCol < m_colCount Then
        hasPick = (m_cols(curCol).HasPickList And m_cols(curCol).PickListCount > 0)
    End If
    '
    Select Case KeyCode.Value
        Case vbKeyDown
            If hasPick Then
                If Not (m_fltDropOpen And m_fltDropMode = dpmPickList) Then
                    OpenPickListPopup m_inputState.ViewRow, curCol, m_inputBox.Value, True
                ElseIf m_fltDropVisCount > 0 Then
                    m_fltDropHoverVis = -1
                    m_pickUserNavigated = True
                    m_pickSelVisIdx = IIf(m_pickSelVisIdx < 0, 0, MinLng(m_fltDropVisCount - 1, m_pickSelVisIdx + 1))
                    ScrollPickListIntoView m_pickSelVisIdx
                    InvalidateFilterDropPool
                    RenderFilterDropList m_fltDropListFrame.ScrollTop
                End If
                KeyCode.Value = 0
                Exit Sub
            End If
        '
        Case vbKeyUp
            If hasPick And m_fltDropOpen And m_fltDropMode = dpmPickList Then
                If m_fltDropVisCount > 0 Then
                    m_fltDropHoverVis = -1
                    m_pickUserNavigated = True
                    m_pickSelVisIdx = IIf(m_pickSelVisIdx <= 0, 0, m_pickSelVisIdx - 1)
                    ScrollPickListIntoView m_pickSelVisIdx
                    InvalidateFilterDropPool
                    RenderFilterDropList m_fltDropListFrame.ScrollTop
                End If
                KeyCode.Value = 0
                Exit Sub
            End If
        '
        Case vbKeyReturn
            If hasPick Then ApplySelectedPickListItemIfNeeded curCol
            Dim fillRange As Boolean: fillRange = (((Shift And 2) <> 0) Or IsCtrlDown())
            CommitActiveInput True, fillRange
            Me.SetFocus
            KeyCode.Value = 0
        '
        Case vbKeyEscape
            If hasPick And m_fltDropOpen And m_fltDropMode = dpmPickList And m_pickUserNavigated Then
                CloseFilterDropdown
                KeyCode.Value = 0
                Exit Sub
            End If
            CommitActiveInput False, False
            Me.SetFocus
            KeyCode.Value = 0
        '
        Case vbKeyTab
            If hasPick Then ApplySelectedPickListItemIfNeeded curCol
            Dim stepDir As Long: stepDir = IIf((Shift And 1) <> 0, -1, 1)
            Dim prevVRow As Long: prevVRow = m_inputState.ViewRow
            CommitActiveInput True, False
            If m_viewCount <= 0 Or m_locked Or Not m_enabled Then
                Me.SetFocus
                KeyCode.Value = 0
                Exit Sub
            End If
            Dim nextCol As Long: nextCol = curCol + stepDir
            Do While nextCol >= 0 And nextCol < m_colCount
                If m_cols(nextCol).Visible And m_cols(nextCol).Width > 0! Then
                    If m_cols(nextCol).Editable And m_cols(nextCol).ColType <> lbColCheckBox And m_cols(nextCol).ColType <> lbColColorSwatch Then
                        Dim targetVRow As Long
                        targetVRow = IIf(m_activeViewRow >= 0, m_activeViewRow, ClampLng(prevVRow, 0, m_viewCount - 1))
                        ProcessCellSelection targetVRow, nextCol, False
                        BeginCellEdit targetVRow, nextCol
                        KeyCode.Value = 0
                        Exit Sub
                    End If
                End If
                nextCol = nextCol + stepDir
            Loop
            Me.SetFocus
            KeyCode.Value = 0
    End Select
End Sub

Private Sub m_inputBox_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    ' Catch Ctrl+Enter translated as ASCII 10 (LF) by MSForms on some keyboard drivers
    If KeyAscii.Value = 10 And m_inputState.Active Then
        KeyAscii.Value = 0
        ApplySelectedPickListItemIfNeeded m_inputState.Col
        CommitActiveInput True, True
        Me.SetFocus
    End If
End Sub

Private Sub ToggleCheckBoxCell(ByVal ViewRow As Long, ByVal Col As Long)
    Dim srcRow As Long: srcRow = m_viewMap(ViewRow)
    Dim oldVal As Variant: oldVal = m_data(Col, srcRow)
    Dim curBool As Boolean
    If Not IsError(oldVal) Then
        If IsNumeric(oldVal) Or VarType(oldVal) = vbBoolean Then curBool = CBool(oldVal)
    End If
    Dim newVal As Variant: newVal = Not curBool
    Dim cancelChange As Boolean
    RaiseEvent CellValueChanged(srcRow, Col, oldVal, newVal, cancelChange)
    If Not cancelChange And Not VariantsEqual(oldVal, newVal) Then
        Dim prevBoundChk As Variant
        If m_updateDepth = 0 Then prevBoundChk = Me.Value
        BeginUndoBatch srcRow, Col
        RecordUndoCell srcRow, Col, oldVal, newVal
        CommitUndoBatch
        Dim prevViewChk As Long: prevViewChk = m_viewCount
        m_data(Col, srcRow) = newVal
        m_cols(Col).StatsValid = False
        InvalidateCellDisplayAndSearch srcRow, Col
        m_canNarrowPrev = False
        Dim rebuildChk As Boolean: rebuildChk = NeedsProjectionRebuildForCol(Col)
        InvalidatePoolBindings
        RequestRefresh DataChanged:=rebuildChk, LayoutChanged:=rebuildChk
        If rebuildChk Then
            If m_updateDepth = 0 Then
                RestoreActiveSourceRow srcRow
                If m_viewCount <> prevViewChk Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
            Else
                m_dirtyFilterEvent = True
            End If
        End If
        If m_updateDepth = 0 Then
            If Not VariantsEqual(prevBoundChk, Me.Value) Then RaiseEvent Change
        End If
    End If
End Sub

Private Function ToggleSelectedCheckBoxes() As Boolean
    Dim c As Long, v As Long, srcR As Long
    Dim hasEditableChk As Boolean
    '
    If Me.HasCellSelection Then
        For c = m_selCol1 To m_selCol2
            If m_cols(c).Visible And m_cols(c).Width > 0! And m_cols(c).ColType = lbColCheckBox And m_cols(c).Editable Then
                hasEditableChk = True
                Exit For
            End If
        Next c
        If Not hasEditableChk Then Exit Function
        '
        ' Determine target state from anchor/first checkbox in selection
        Dim refCol As Long: refCol = c
        If m_activeCol >= m_selCol1 And m_activeCol <= m_selCol2 Then
            If m_cols(m_activeCol).Visible And m_cols(m_activeCol).ColType = lbColCheckBox And m_cols(m_activeCol).Editable Then
                refCol = m_activeCol
            End If
        End If
        Dim refRow As Long: refRow = IIf(m_activeViewRow >= m_selRow1 And m_activeViewRow <= m_selRow2, m_activeViewRow, m_selRow1)
        Dim refVal As Variant: refVal = m_data(refCol, m_viewMap(refRow))
        Dim refBool As Boolean
        If Not IsError(refVal) Then
            If IsNumeric(refVal) Or VarType(refVal) = vbBoolean Then refBool = CBool(refVal)
        End If
        Dim targetBool As Boolean: targetBool = Not refBool
        Dim anyChanged As Boolean, needsRebuild As Boolean, cancelChk As Boolean, oldV As Variant, newV As Variant
        Dim prevBoundBatch As Variant
        If m_updateDepth = 0 Then prevBoundBatch = Me.Value
        Dim actSrc As Long: actSrc = ActiveSourceRow()
        BeginUndoBatch IIf(actSrc >= 0, actSrc, m_viewMap(refRow)), refCol
        Dim chkColOk() As Boolean, chkColReb() As Boolean
        ReDim chkColOk(m_selCol1 To m_selCol2)
        ReDim chkColReb(m_selCol1 To m_selCol2)
        For c = m_selCol1 To m_selCol2
            If m_cols(c).Visible And m_cols(c).Width > 0! And m_cols(c).ColType = lbColCheckBox And m_cols(c).Editable Then
                chkColOk(c) = True
                chkColReb(c) = NeedsProjectionRebuildForCol(c)
            End If
        Next c
        '
        For v = m_selRow1 To m_selRow2
            srcR = m_viewMap(v)
            For c = m_selCol1 To m_selCol2
                If chkColOk(c) Then
                    oldV = m_data(c, srcR)
                    Dim curB As Boolean: curB = False
                    If Not IsError(oldV) Then
                        If IsNumeric(oldV) Or VarType(oldV) = vbBoolean Then curB = CBool(oldV)
                    End If
                    If curB <> targetBool Then
                        newV = targetBool
                        cancelChk = False
                        RaiseEvent CellValueChanged(srcR, c, oldV, newV, cancelChk)
                        If Not cancelChk And Not VariantsEqual(oldV, newV) Then
                            RecordUndoCell srcR, c, oldV, newV
                            m_data(c, srcR) = newV
                            m_cols(c).StatsValid = False
                            InvalidateCellDisplayAndSearch srcR, c
                            anyChanged = True
                            If chkColReb(c) Then needsRebuild = True
                        End If
                    End If
                End If
            Next c
        Next v
        CommitUndoBatch
        If anyChanged Then
            m_canNarrowPrev = False
            Dim prevViewBatch As Long: prevViewBatch = m_viewCount
            InvalidatePoolBindings
            RequestRefresh DataChanged:=needsRebuild, LayoutChanged:=needsRebuild
            If needsRebuild Then
                If m_updateDepth = 0 Then
                    RestoreActiveSourceRow actSrc
                    If m_viewCount <> prevViewBatch Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
                Else
                    m_dirtyFilterEvent = True
                End If
            End If
            If m_updateDepth = 0 Then
                If Not VariantsEqual(prevBoundBatch, Me.Value) Then RaiseEvent Change
            End If
        End If
        ToggleSelectedCheckBoxes = True
        Exit Function
    End If
    '
    If IsVisibleCol(m_activeCol) Then
        If m_cols(m_activeCol).ColType = lbColCheckBox And m_cols(m_activeCol).Editable Then
            If Me.SelectionCount > 1 Then
                Dim prevBoundRows As Variant
                If m_updateDepth = 0 Then prevBoundRows = Me.Value
                Dim baseV As Variant: baseV = m_data(m_activeCol, m_viewMap(m_activeViewRow))
                Dim baseB As Boolean
                If Not IsError(baseV) Then
                    If IsNumeric(baseV) Or VarType(baseV) = vbBoolean Then baseB = CBool(baseV)
                End If
                Dim wantB As Boolean: wantB = Not baseB
                Dim chgRows As Boolean, rebRows As Boolean, canR As Boolean, nvR As Variant, oldR As Variant
                Dim colRebRows As Boolean: colRebRows = NeedsProjectionRebuildForCol(m_activeCol)
                Dim keepAct As Long: keepAct = ActiveSourceRow()
                BeginUndoBatch IIf(keepAct >= 0, keepAct, m_viewMap(m_activeViewRow)), m_activeCol
                For v = 0 To m_viewCount - 1
                    srcR = m_viewMap(v)
                    If m_selected(srcR) Then
                        oldR = m_data(m_activeCol, srcR)
                        Dim rB As Boolean: rB = False
                        If Not IsError(oldR) Then
                            If IsNumeric(oldR) Or VarType(oldR) = vbBoolean Then
                                rB = CBool(oldR)
                            End If
                        End If
                        If rB <> wantB Then
                            nvR = wantB
                            canR = False
                            RaiseEvent CellValueChanged(srcR, m_activeCol, oldR, nvR, canR)
                            If Not canR And Not VariantsEqual(oldR, nvR) Then
                                RecordUndoCell srcR, m_activeCol, oldR, nvR
                                m_data(m_activeCol, srcR) = nvR
                                m_cols(m_activeCol).StatsValid = False
                                InvalidateCellDisplayAndSearch srcR, m_activeCol
                                chgRows = True
                                If colRebRows Then rebRows = True
                            End If
                        End If
                    End If
                Next v
                CommitUndoBatch
                If chgRows Then
                    m_canNarrowPrev = False
                    Dim prevViewRows As Long: prevViewRows = m_viewCount
                    InvalidatePoolBindings
                    RequestRefresh DataChanged:=rebRows, LayoutChanged:=rebRows
                    If rebRows Then
                        If m_updateDepth = 0 Then
                            RestoreActiveSourceRow keepAct
                            If m_viewCount <> prevViewRows Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
                        Else
                            m_dirtyFilterEvent = True
                        End If
                    End If
                    If m_updateDepth = 0 Then
                        If Not VariantsEqual(prevBoundRows, Me.Value) Then RaiseEvent Change
                    End If
                End If
            Else
                ToggleCheckBoxCell m_activeViewRow, m_activeCol
            End If
            ToggleSelectedCheckBoxes = True
        End If
    End If
End Function

Private Sub ClearSelectedEditableCells()
    If m_viewCount <= 0 Then Exit Sub
    If Not Me.HasCellSelection And Me.SelectionCount = 0 And (m_activeViewRow < 0 Or m_activeViewRow >= m_viewCount) Then
        Exit Sub
    End If
    Dim emptyStr As String: emptyStr = vbNullString
    Dim st As InputModeState
    st.Active = False
    st.ViewRow = IIf(m_activeViewRow >= 0 And m_activeViewRow < m_viewCount, m_activeViewRow, 0)
    st.SourceRow = m_viewMap(st.ViewRow)
    st.Col = IIf(m_activeCol >= 0 And m_activeCol < m_colCount, m_activeCol, MaxLng(0, FirstVisibleColumn()))
    ApplyMultiCellEdit st, emptyStr
End Sub

'-------------------------------------------------------------------------------
' Native Clipboard Read/Write, TSV Paste, Undo/Redo Ring Buffer & Layout Codec
'-------------------------------------------------------------------------------
Private Sub PutClipboardTextNative(ByRef textVal As String)
    If LenB(textVal) = 0 Then Exit Sub
    Dim copiedOk As Boolean
    If Not m_focusSink Is Nothing Then
        On Error Resume Next
        m_focusSink.MultiLine = True
        m_focusSink.Value = textVal
        m_focusSink.SelStart = 0
        m_focusSink.SelLength = Len(textVal)
        m_focusSink.Copy
        copiedOk = (Err.Number = 0)
        Err.Clear
        m_focusSink.Value = vbNullString
        m_focusSink.MultiLine = False
        On Error GoTo 0
    End If
    If Not copiedOk Then
        On Error Resume Next
        Dim dobj As New MSForms.DataObject
        dobj.SetText textVal
        dobj.PutInClipboard
        On Error GoTo 0
    End If
End Sub

Private Function ReadClipboardTextNative() As String
    Dim res As String
    If Not m_focusSink Is Nothing Then
        On Error Resume Next
        m_focusSink.MultiLine = True
        m_focusSink.Value = vbNullString
        m_focusSink.Paste
        If Err.Number = 0 Then res = m_focusSink.Value
        Err.Clear
        m_focusSink.Value = vbNullString
        m_focusSink.MultiLine = False
        On Error GoTo 0
    End If
    If LenB(res) = 0 Then
        On Error Resume Next
        Dim dobj As New MSForms.DataObject
        dobj.GetFromClipboard
        If Err.Number = 0 Then res = dobj.GetText
        Err.Clear
        On Error GoTo 0
    End If
    ReadClipboardTextNative = res
End Function

Private Sub ParseTSVMatrix(ByRef rawText As String _
                         , ByRef outRows() As Variant _
                         , ByRef outRowCnt As Long _
                         , ByRef outMaxCols As Long)
    outRowCnt = 0
    outMaxCols = 0
    Dim n As Long: n = Len(rawText)
    If n <= 0 Then Exit Sub
    '
    ' Trim single trailing CrLf / Lf appended by Excel on Ctrl+C
    Dim trimmedCrLf As Boolean
    If n >= 2 Then
        If Mid$(rawText, n - 1, 2) = vbCrLf Then
            n = n - 2
            trimmedCrLf = True
        End If
    End If
    If Not trimmedCrLf And n >= 1 Then
        If Mid$(rawText, n, 1) = vbLf Or Mid$(rawText, n, 1) = vbCr Then n = n - 1
    End If
    If n <= 0 Then
        ReDim outRows(0 To 0)
        Dim emptyRow(0 To 0) As String
        emptyRow(0) = vbNullString
        outRows(0) = emptyRow
        outRowCnt = 1
        outMaxCols = 1
        Exit Sub
    End If
    '
    Dim rowCap As Long: rowCap = 16
    ReDim outRows(0 To rowCap - 1)
    Dim colCap As Long: colCap = 8
    Dim curCells() As String: ReDim curCells(0 To colCap - 1)
    Dim colCnt As Long: colCnt = 0
    Dim i As Long: i = 1
    Dim ch As String, cellStart As Long, inQuotes As Boolean, cellBuf As String
    '
    Do While i <= n
        ch = Mid$(rawText, i, 1)
        If ch = """" Then
            ' Quoted TSV field (RFC 4180 / Excel multi-line cell)
            inQuotes = True
            cellBuf = vbNullString
            i = i + 1
            Do While i <= n
                ch = Mid$(rawText, i, 1)
                If ch = """" Then
                    If i < n And Mid$(rawText, i + 1, 1) = """" Then
                        cellBuf = cellBuf & """"
                        i = i + 2
                    Else
                        inQuotes = False
                        i = i + 1
                        Exit Do
                    End If
                Else
                    cellBuf = cellBuf & ch
                    i = i + 1
                End If
            Loop
            ' Consume any trailing characters up to next tab or newline
            Do While i <= n
                ch = Mid$(rawText, i, 1)
                If ch = vbTab Or ch = vbCr Or ch = vbLf Then Exit Do
                cellBuf = cellBuf & ch
                i = i + 1
            Loop
        Else
            cellStart = i
            Do While i <= n
                ch = Mid$(rawText, i, 1)
                If ch = vbTab Or ch = vbCr Or ch = vbLf Then Exit Do
                i = i + 1
            Loop
            cellBuf = Mid$(rawText, cellStart, i - cellStart)
        End If
        '
        If colCnt >= colCap Then
            colCap = colCap * 2
            ReDim Preserve curCells(0 To colCap - 1)
        End If
        curCells(colCnt) = cellBuf
        colCnt = colCnt + 1
        '
        If i > n Then
            Exit Do
        ElseIf ch = vbTab Then
            i = i + 1
            If i > n Then
                If colCnt >= colCap Then
                    colCap = colCap * 2
                    ReDim Preserve curCells(0 To colCap - 1)
                End If
                curCells(colCnt) = vbNullString
                colCnt = colCnt + 1
            End If
        ElseIf ch = vbCr Or ch = vbLf Then
            If ch = vbCr And i < n And Mid$(rawText, i + 1, 1) = vbLf Then i = i + 2 Else i = i + 1
            ReDim Preserve curCells(0 To colCnt - 1)
            If outRowCnt >= rowCap Then
                rowCap = rowCap * 2
                ReDim Preserve outRows(0 To rowCap - 1)
            End If
            outRows(outRowCnt) = curCells
            If colCnt > outMaxCols Then outMaxCols = colCnt
            outRowCnt = outRowCnt + 1
            colCap = MaxLng(8, colCnt)
            ReDim curCells(0 To colCap - 1)
            colCnt = 0
            If i > n Then
                curCells(0) = vbNullString
                colCnt = 1
            End If
        End If
    Loop
    '
    If colCnt > 0 Then
        ReDim Preserve curCells(0 To colCnt - 1)
        If outRowCnt >= rowCap Then
            rowCap = rowCap + 1
            ReDim Preserve outRows(0 To rowCap - 1)
        End If
        outRows(outRowCnt) = curCells
        If colCnt > outMaxCols Then outMaxCols = colCnt
        outRowCnt = outRowCnt + 1
    End If
    If outRowCnt > 0 Then ReDim Preserve outRows(0 To outRowCnt - 1)
End Sub

Private Function ApplySinglePasteFillToSelection(ByRef cellStr As String) As Long
    Dim v As Long, c As Long, srcR As Long
    Dim oldVal As Variant, newVal As Variant, rejected As Boolean, cancelCell As Boolean
    Dim changedCnt As Long, needsRebuild As Boolean
    Dim prevBoundFill As Variant
    If m_updateDepth = 0 Then prevBoundFill = Me.Value
    Dim ancRow As Long: ancRow = IIf(m_activeViewRow >= 0 And m_activeViewRow < m_viewCount, m_activeViewRow, 0)
    Dim ancSrc As Long: ancSrc = m_viewMap(ancRow)
    Dim ancCol As Long: ancCol = IIf(m_activeCol >= 0 And m_activeCol < m_colCount, m_activeCol, MaxLng(0, FirstVisibleColumn()))
    BeginUndoBatch ancSrc, ancCol
    '
    If Me.HasCellSelection Then
        For v = m_selRow1 To m_selRow2
            srcR = m_viewMap(v)
            For c = m_selCol1 To m_selCol2
                If m_cols(c).Visible And m_cols(c).Width > 0! And m_cols(c).Editable And m_cols(c).ColType <> lbColColorSwatch Then
                    oldVal = m_data(c, srcR)
                    rejected = False
                    newVal = CoercePasteOrTypedForCell(cellStr, c, oldVal, ancCol, ancSrc, rejected)
                    If Not rejected And Not VariantsEqual(oldVal, newVal) Then
                        cancelCell = False
                        RaiseEvent CellValueChanged(srcR, c, oldVal, newVal, cancelCell)
                        If Not cancelCell And Not VariantsEqual(oldVal, newVal) Then
                            RecordUndoCell srcR, c, oldVal, newVal
                            m_data(c, srcR) = newVal
                            m_cols(c).StatsValid = False
                            InvalidateCellDisplayAndSearch srcR, c
                            changedCnt = changedCnt + 1
                            If NeedsProjectionRebuildForCol(c) Then needsRebuild = True
                        End If
                    End If
                End If
            Next c
        Next v
    ElseIf IsVisibleCol(ancCol) And m_cols(ancCol).Editable And m_cols(ancCol).ColType <> lbColColorSwatch Then
        For v = 0 To m_viewCount - 1
            srcR = m_viewMap(v)
            If m_selected(srcR) Then
                oldVal = m_data(ancCol, srcR)
                rejected = False
                newVal = CoercePasteOrTypedForCell(cellStr, ancCol, oldVal, ancCol, ancSrc, rejected)
                If Not rejected And Not VariantsEqual(oldVal, newVal) Then
                    cancelCell = False
                    RaiseEvent CellValueChanged(srcR, ancCol, oldVal, newVal, cancelCell)
                    If Not cancelCell And Not VariantsEqual(oldVal, newVal) Then
                        RecordUndoCell srcR, ancCol, oldVal, newVal
                        m_data(ancCol, srcR) = newVal
                        m_cols(ancCol).StatsValid = False
                        InvalidateCellDisplayAndSearch srcR, ancCol
                        changedCnt = changedCnt + 1
                        If NeedsProjectionRebuildForCol(ancCol) Then needsRebuild = True
                    End If
                End If
            End If
        Next v
    End If
    '
    CommitUndoBatch
    If changedCnt > 0 Then
        Dim prevV As Long: prevV = m_viewCount
        InvalidatePoolBindings
        RequestRefresh DataChanged:=needsRebuild, LayoutChanged:=needsRebuild
        If needsRebuild Then
            If m_updateDepth = 0 Then
                RestoreActiveSourceRow ancSrc
                If m_viewCount <> prevV Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
            Else
                m_dirtyFilterEvent = True
            End If
        End If
        If m_updateDepth = 0 Then
            If Not VariantsEqual(prevBoundFill, Me.Value) Then RaiseEvent Change
        End If
    End If
    ApplySinglePasteFillToSelection = changedCnt
End Function

Private Sub BeginUndoBatch(ByVal anchorSrcRow As Long, ByVal anchorCol As Long)
    m_curUndoCount = 0
    m_curUndoAnchorSrc = anchorSrcRow
    m_curUndoAnchorCol = anchorCol
End Sub

Private Sub RecordUndoCell(ByVal srcRow As Long _
                         , ByVal colIdx As Long _
                         , ByRef oldVal As Variant _
                         , ByRef newVal As Variant _
                         , Optional ByVal hadSwOvr As Boolean = False _
                         , Optional ByVal oldSwOvr As Long = 0)
    If m_curUndoCount >= m_curUndoCap Then
        m_curUndoCap = IIf(m_curUndoCap = 0, 16, m_curUndoCap * 2)
        ReDim Preserve m_curUndoItems(0 To m_curUndoCap - 1)
    End If
    With m_curUndoItems(m_curUndoCount)
        .SourceRow = srcRow
        .Col = colIdx
        .OldVal = oldVal
        .NewVal = newVal
        .HadSwatchOvr = hadSwOvr
        .OldSwatchOvr = oldSwOvr
    End With
    m_curUndoCount = m_curUndoCount + 1
End Sub

Private Sub CommitUndoBatch()
    If m_curUndoCount <= 0 Then Exit Sub
    If Not m_undoAlloc Then
        ReDim m_undoRing(0 To MAX_UNDO_STEPS - 1)
        m_undoAlloc = True
    End If
    Dim copied() As UndoCellEntry
    ReDim copied(0 To m_curUndoCount - 1)
    Dim i As Long
    For i = 0 To m_curUndoCount - 1
        copied(i) = m_curUndoItems(i)
    Next i
    With m_undoRing(m_undoHead)
        .Count = m_curUndoCount
        .AnchorSrcRow = m_curUndoAnchorSrc
        .AnchorCol = m_curUndoAnchorCol
        .Items = copied
    End With
    m_undoHead = (m_undoHead + 1) Mod MAX_UNDO_STEPS
    If m_undoCount < MAX_UNDO_STEPS Then m_undoCount = m_undoCount + 1
    m_redoCount = 0
    m_curUndoCount = 0
    m_undoRev = m_undoRev + 1
End Sub

Private Sub ClearUndoHistory()
    If m_undoAlloc Then
        Erase m_undoRing
        m_undoAlloc = False
    End If
    Erase m_curUndoItems
    m_curUndoCap = 0
    m_curUndoCount = 0
    m_undoHead = 0
    m_undoCount = 0
    m_redoCount = 0
    m_undoRev = m_undoRev + 1
End Sub

Private Sub PruneCellFromUndoHistory(ByVal srcRow As Long, ByVal colIdx As Long)
    If Not m_undoAlloc Then Exit Sub
    Dim totalSlots As Long: totalSlots = MinLng(MAX_UNDO_STEPS, m_undoCount + m_redoCount)
    If totalSlots <= 0 Then Exit Sub
    Dim oldestSlot As Long: oldestSlot = (m_undoHead - m_undoCount + MAX_UNDO_STEPS) Mod MAX_UNDO_STEPS
    Dim s As Long, slotIdx As Long, rIdx As Long, wIdx As Long
    For s = 0 To totalSlots - 1
        slotIdx = (oldestSlot + s) Mod MAX_UNDO_STEPS
        With m_undoRing(slotIdx)
            If .Count > 0 Then
                wIdx = 0
                For rIdx = 0 To .Count - 1
                    If .Items(rIdx).SourceRow <> srcRow Or .Items(rIdx).Col <> colIdx Then
                        If wIdx <> rIdx Then .Items(wIdx) = .Items(rIdx)
                        wIdx = wIdx + 1
                    End If
                Next rIdx
                .Count = wIdx
                If wIdx = 0 Then Erase .Items
            End If
        End With
    Next s
    '
    ' Compact out any completely emptied batches while preserving undo/redo split
    Dim keptBatches() As UndoBatch
    ReDim keptBatches(0 To MAX_UNDO_STEPS - 1)
    Dim newUndoCnt As Long, newRedoCnt As Long
    For s = 0 To m_undoCount - 1
        slotIdx = (oldestSlot + s) Mod MAX_UNDO_STEPS
        If m_undoRing(slotIdx).Count > 0 Then
            keptBatches(newUndoCnt) = m_undoRing(slotIdx)
            newUndoCnt = newUndoCnt + 1
        End If
    Next s
    For s = 0 To m_redoCount - 1
        slotIdx = (m_undoHead + s) Mod MAX_UNDO_STEPS
        If m_undoRing(slotIdx).Count > 0 Then
            keptBatches(newUndoCnt + newRedoCnt) = m_undoRing(slotIdx)
            newRedoCnt = newRedoCnt + 1
        End If
    Next s
    If newUndoCnt <> m_undoCount Or newRedoCnt <> m_redoCount Then
        If newUndoCnt + newRedoCnt = 0 Then
            ClearUndoHistory
        Else
            m_undoRing = keptBatches
            m_undoCount = newUndoCnt
            m_redoCount = newRedoCnt
            m_undoHead = newUndoCnt Mod MAX_UNDO_STEPS
            m_undoRev = m_undoRev + 1
        End If
    Else
        m_undoRev = m_undoRev + 1
    End If
End Sub

Private Function ApplyUndoRedoBatch(ByVal slotIdx As Long, ByVal isUndo As Boolean) As Boolean
    If Not m_undoAlloc Then Exit Function
    Dim batchSnap As UndoBatch: batchSnap = m_undoRing(slotIdx)
    Dim cnt As Long: cnt = batchSnap.Count
    If cnt <= 0 Then Exit Function
    Dim startRev As Long: startRev = m_undoRev
    '
    Dim prevBoundU As Variant
    If m_updateDepth = 0 Then prevBoundU = Me.Value
    Dim i As Long, stepStart As Long, stepEnd As Long, stepInc As Long
    If isUndo Then
        stepStart = cnt - 1: stepEnd = 0: stepInc = -1
    Else
        stepStart = 0: stepEnd = cnt - 1: stepInc = 1
    End If
    '
    Dim anyApplied As Boolean, needsRebuild As Boolean, styleChanged As Boolean
    Dim srcR As Long, colIdx As Long, curVal As Variant, targetVal As Variant, cancelCell As Boolean
    Dim hadSw As Boolean, oldSw As Long
    For i = stepStart To stepEnd Step stepInc
        srcR = batchSnap.Items(i).SourceRow
        colIdx = batchSnap.Items(i).Col
        hadSw = batchSnap.Items(i).HadSwatchOvr
        oldSw = batchSnap.Items(i).OldSwatchOvr
        If srcR >= 0 And srcR < m_totalRows And colIdx >= 0 And colIdx < m_colCount Then
            curVal = m_data(colIdx, srcR)
            If isUndo Then
                targetVal = batchSnap.Items(i).OldVal
            Else
                targetVal = batchSnap.Items(i).NewVal
            End If
            If Not VariantsEqual(curVal, targetVal) Or hadSw Then
                cancelCell = False
                RaiseEvent CellValueChanged(srcR, colIdx, curVal, targetVal, cancelCell)
                If Not cancelCell Then
                    m_data(colIdx, srcR) = targetVal
                    If m_undoAlloc And m_undoRev = startRev Then
                        If isUndo Then
                            m_undoRing(slotIdx).Items(i).OldVal = targetVal
                        Else
                            m_undoRing(slotIdx).Items(i).NewVal = targetVal
                        End If
                    End If
                    If hadSw Then
                        If isUndo Then
                            Dim csIdx As Long: csIdx = FindOrCreateCellStyleIndex(srcR, colIdx)
                            m_cellStyles(csIdx).Style.HasSwatchColor = True
                            m_cellStyles(csIdx).Style.SwatchColor = oldSw
                        Else
                            Dim remIdx As Long: remIdx = FindCellStyleIndex(srcR, colIdx)
                            If remIdx >= 0 Then m_cellStyles(remIdx).Style.HasSwatchColor = False
                        End If
                        styleChanged = True
                    End If
                    m_cols(colIdx).StatsValid = False
                    InvalidateCellDisplayAndSearch srcR, colIdx
                    anyApplied = True
                    If NeedsProjectionRebuildForCol(colIdx) Then needsRebuild = True
                ElseIf m_undoAlloc And m_undoRev = startRev Then
                    ' Neutralize cancelled entry so advancing the stack keeps Redo/Undo consistent
                    m_undoRing(slotIdx).Items(i).OldVal = curVal
                    m_undoRing(slotIdx).Items(i).NewVal = curVal
                    m_undoRing(slotIdx).Items(i).HadSwatchOvr = False
                End If
            Else
                anyApplied = True
            End If
        End If
    Next i
    '
    If anyApplied Then
        Dim prevV As Long: prevV = m_viewCount
        Dim ancSrc As Long: ancSrc = batchSnap.AnchorSrcRow
        Dim ancCol As Long: ancCol = batchSnap.AnchorCol
        If styleChanged Then m_anchorBgValid = False
        InvalidatePoolBindings
        RequestRefresh DataChanged:=needsRebuild, LayoutChanged:=needsRebuild
        If m_updateDepth = 0 Then
            Dim prevActR As Long: prevActR = m_activeViewRow
            Dim prevActC As Long: prevActC = m_activeCol
            Dim targetVRow As Long: targetVRow = SourceToViewRow(ancSrc)
            If targetVRow >= 0 And IsVisibleCol(ancCol) Then
                ProcessCellSelection targetVRow, ancCol, False
            End If
            If m_activeViewRow = prevActR And m_activeCol = prevActC Then
                If Not VariantsEqual(prevBoundU, Me.Value) Then RaiseEvent Change
            End If
            If needsRebuild And m_viewCount <> prevV Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        ElseIf needsRebuild Then
            m_dirtyFilterEvent = True
        End If
    End If
    ApplyUndoRedoBatch = anyApplied
End Function

Private Function EscapeLayoutToken(ByRef s As String) As String
    If LenB(s) = 0 Then Exit Function
    Dim res As String: res = Replace(s, "%", "%25")
    res = Replace(res, "|", "%7C")
    res = Replace(res, ";", "%3B")
    res = Replace(res, ",", "%2C")
    res = Replace(res, ":", "%3A")
    res = Replace(res, "=", "%3D")
    res = Replace(res, "~", "%7E")
    res = Replace(res, vbCr, "%0D")
    res = Replace(res, vbLf, "%0A")
    EscapeLayoutToken = res
End Function

Private Function UnescapeLayoutToken(ByRef s As String) As String
    If LenB(s) = 0 Then Exit Function
    If InStr(1, s, "%", vbBinaryCompare) = 0 Then
        UnescapeLayoutToken = s
        Exit Function
    End If
    Dim res As String: res = Replace(s, "%0A", vbLf)
    res = Replace(res, "%0D", vbCr)
    res = Replace(res, "%7E", "~")
    res = Replace(res, "%3D", "=")
    res = Replace(res, "%3A", ":")
    res = Replace(res, "%2C", ",")
    res = Replace(res, "%3B", ";")
    res = Replace(res, "%7C", "|")
    res = Replace(res, "%25", "%")
    UnescapeLayoutToken = res
End Function

Private Sub SyncSummaryRowVisibilityFromCols()
    Dim c As Long, anySum As Boolean
    For c = 0 To m_colCount - 1
        If m_cols(c).SummaryType <> lbSumNone Then
            anySum = True
            Exit For
        End If
    Next c
    If anySum Then m_showSummaryRow = True
End Sub

Private Sub EnsureSummaryChrome()
    If m_summaryBuilt Or m_hostFrame Is Nothing Then Exit Sub
    '
    Set m_summaryLine = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SumLine", False)
    InitSolidLine m_summaryLine, m_gridLineColor
    '
    Set m_summaryBg = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SumBg", False)
    InitSolidLine m_summaryBg, m_headerBackColor
    '
    Set m_frozenSummaryFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "FrzSum", False)
    InitBorderlessFrame m_frozenSummaryFrame, m_headerBackColor
    m_frozenSummaryFrame.TabStop = False
    '
    Set m_summaryCornerBg = m_frozenSummaryFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SumCornerBg", False)
    InitSolidLine m_summaryCornerBg, m_headerBackColor
    Set m_summaryCornerRightDiv = m_frozenSummaryFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SumCornerDiv", False)
    InitSolidLine m_summaryCornerRightDiv, m_gridLineColor
    '
    Set m_summaryFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "ScrSum", False)
    InitBorderlessFrame m_summaryFrame, m_headerBackColor
    m_summaryFrame.TabStop = False
    '
    Set m_frozenSummaryOverlay = CreateHitOverlay(m_frozenSummaryFrame, m_ctlPrefix & "FrzSumHit")
    Set m_summaryOverlay = CreateHitOverlay(m_summaryFrame, m_ctlPrefix & "SumHit")
    '
    m_summaryZOrderDirty = True
    m_summaryBuilt = True
End Sub

Private Sub EnsureSummaryColumnControls()
    If Not m_summaryBuilt Then Exit Sub
    If m_colCount > m_summaryColCap Then
        ReDim Preserve m_summaryLabels(0 To m_colCount - 1)
        ReDim Preserve m_summaryColPaneIsFrozen(0 To m_colCount - 1)
        m_summaryColCap = m_colCount
    End If
    '
    Dim c As Long
    Dim targetFr As MSForms.Frame
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! And m_cols(c).SummaryType <> lbSumNone Then
            Dim wantFrozen As Boolean: wantFrozen = m_cols(c).IsFrozen
            Set targetFr = IIf(wantFrozen, m_frozenSummaryFrame, m_summaryFrame)
            If m_summaryColPaneIsFrozen(c) <> wantFrozen Then
                If Not m_summaryLabels(c) Is Nothing Then
                    Dim oldFr As MSForms.Frame: Set oldFr = IIf(m_summaryColPaneIsFrozen(c), m_frozenSummaryFrame, m_summaryFrame)
                    oldFr.Controls.Remove m_summaryLabels(c).Name
                    Set m_summaryLabels(c) = Nothing
                End If
                m_summaryColPaneIsFrozen(c) = wantFrozen
            End If
            If m_summaryLabels(c) Is Nothing Then
                Set m_summaryLabels(c) = targetFr.Controls.Add(PROG_LABEL, m_ctlPrefix & "SumLbl_" & c, False)
                With m_summaryLabels(c)
                    .BackStyle = fmBackStyleTransparent
                    .BorderStyle = fmBorderStyleNone
                    .WordWrap = False
                    SyncLabelFont m_summaryLabels(c)
                    SetFontBoldSafe .Font, True
                End With
                m_summaryColPaneIsFrozen(c) = wantFrozen
                m_summaryZOrderDirty = True
            End If
        ElseIf c < m_summaryColCap Then
            If Not m_summaryLabels(c) Is Nothing Then
                If m_summaryLabels(c).Visible Then m_summaryLabels(c).Visible = False
            End If
        End If
    Next c
    '
    For c = m_colCount To m_summaryColCap - 1
        If Not m_summaryLabels(c) Is Nothing Then
            If m_summaryLabels(c).Visible Then m_summaryLabels(c).Visible = False
        End If
    Next c
End Sub

Private Sub RebuildSummaryZOrderStack()
    If Not m_summaryBuilt Then Exit Sub
    Dim c As Long, k As Long
    If Not m_summaryCornerBg Is Nothing Then m_summaryCornerBg.ZOrder 0
    If Not m_summaryCornerRightDiv Is Nothing Then m_summaryCornerRightDiv.ZOrder 0
    For c = 0 To m_summaryColCap - 1
        If Not m_summaryLabels(c) Is Nothing Then m_summaryLabels(c).ZOrder 0
    Next c
    For k = 0 To m_frzSummaryDivCap - 1
        If Not m_frzSummaryDividers(k) Is Nothing Then m_frzSummaryDividers(k).ZOrder 0
    Next k
    For k = 0 To m_summaryDivCap - 1
        If Not m_summaryDividers(k) Is Nothing Then m_summaryDividers(k).ZOrder 0
    Next k
    If Not m_frozenSummaryOverlay Is Nothing Then m_frozenSummaryOverlay.ZOrder 0
    If Not m_summaryOverlay Is Nothing Then m_summaryOverlay.ZOrder 0
    m_summaryZOrderDirty = False
End Sub

Private Function HasAnyColumnSummary() As Boolean
    Dim c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).SummaryType <> lbSumNone Then
            HasAnyColumnSummary = True
            Exit Function
        End If
    Next c
End Function

Private Sub LayoutSummaryBar(ByVal hostInW As Single _
                           , ByVal hasLeftPane As Boolean _
                           , ByVal frozenPaneW As Single _
                           , ByVal rightLeft As Single _
                           , ByVal bodyInW As Single _
                           , ByVal sumLineTop As Single _
                           , ByVal sumDivH As Single _
                           , ByVal sumBandH As Single)
    If Not m_showSummaryRow Or sumBandH <= 0! Then
        m_hasSummaryPane = False
        If m_summaryBuilt Then
            m_summaryLine.Visible = False
            m_summaryBg.Visible = False
            m_frozenSummaryFrame.Visible = False
            m_summaryFrame.Visible = False
        End If
        Exit Sub
    End If
    '
    EnsureSummaryChrome
    Dim sumTop As Single: sumTop = SnapY(sumLineTop + m_pxToPtY)
    '
    m_summaryLine.Move 0!, sumLineTop, hostInW, sumDivH
    m_summaryLine.BackColor = m_gridLineColor
    m_summaryLine.Visible = True
    '
    m_summaryBg.Move 0!, sumTop, hostInW, IIf(m_showFooter, sumBandH, sumBandH + m_pxToPtY)
    m_summaryBg.BackColor = m_headerBackColor
    m_summaryBg.Visible = True
    '
    If hasLeftPane Then
        m_frozenSummaryFrame.Move 0!, sumTop, frozenPaneW, sumBandH
        m_frozenSummaryFrame.BackColor = m_headerBackColor
        m_frozenSummaryFrame.ScrollWidth = m_frozenWidthPt
        m_frozenSummaryFrame.Visible = True
        Dim gutW As Single: gutW = GutterWidthPt()
        If gutW > 0! Then
            m_summaryCornerBg.Move 0!, 0!, gutW, sumBandH
            m_summaryCornerBg.BackColor = m_headerBackColor
            m_summaryCornerBg.Visible = True
            m_summaryCornerRightDiv.Move SnapX(gutW - m_linePtX), 0!, m_linePtX, sumBandH
            m_summaryCornerRightDiv.BackColor = m_gridLineColor
            m_summaryCornerRightDiv.Visible = True
        Else
            m_summaryCornerBg.Visible = False
            m_summaryCornerRightDiv.Visible = False
        End If
        MoveControlIfNeeded m_frozenSummaryOverlay, 0!, 0!, MaxSng(frozenPaneW, m_frozenWidthPt), sumBandH
    Else
        m_frozenSummaryFrame.Visible = False
        m_summaryCornerBg.Visible = False
        m_summaryCornerRightDiv.Visible = False
    End If
    '
    Dim sumCanvasW As Single: sumCanvasW = MaxSng(bodyInW, m_scrollColsWidthPt)
    m_summaryFrame.Move rightLeft, sumTop, MaxSng(6!, bodyInW), sumBandH
    m_summaryFrame.BackColor = m_headerBackColor
    m_summaryFrame.ScrollWidth = sumCanvasW
    Dim prevSumSync As Boolean: prevSumSync = m_inScrollSync
    m_inScrollSync = True
    m_summaryFrame.ScrollLeft = m_bodyFrame.ScrollLeft
    m_inScrollSync = prevSumSync
    m_summaryFrame.Visible = True
    MoveControlIfNeeded m_summaryOverlay, 0!, 0!, sumCanvasW, sumBandH
    m_hasSummaryPane = True
    '
    EnsureSummaryColumnControls
    LayoutPairedGridPane True, hasLeftPane, m_frozenSummaryFrame, "FSumDiv_", sumBandH, True _
        , m_frzSummaryDividers, m_frzSummaryDivCap, m_frzSummaryDivCount, m_summaryZOrderDirty
    LayoutPairedGridPane False, True, m_summaryFrame, "SumDiv_", sumBandH, True _
        , m_summaryDividers, m_summaryDivCap, m_summaryDivCount, m_summaryZOrderDirty
    If m_summaryZOrderDirty Then RebuildSummaryZOrderStack
    '
    ' Keep dropdown & popup frames on top of newly built summary frames if open
    If m_fltDropOpen And Not m_fltDropTopFrame Is Nothing Then
        If m_fltDropTopFrame.Visible Then m_fltDropTopFrame.ZOrder 0
        If Not m_fltDropListFrame Is Nothing Then
            If m_fltDropListFrame.Visible Then m_fltDropListFrame.ZOrder 0
        End If
        If Not m_fltDropCondFrame Is Nothing Then
            If m_fltDropCondFrame.Visible Then m_fltDropCondFrame.ZOrder 0
        End If
        If Not m_fltDropBotFrame Is Nothing Then
            If m_fltDropBotFrame.Visible Then m_fltDropBotFrame.ZOrder 0
        End If
        If Not m_fltOpMenuFrame Is Nothing Then
            If m_fltOpMenuFrame.Visible Then m_fltOpMenuFrame.ZOrder 0
        End If
    End If
    If m_ctxMenuOpen And Not m_ctxMenuFrame Is Nothing Then
        If m_ctxMenuFrame.Visible Then m_ctxMenuFrame.ZOrder 0
    End If
    If m_clrPickOpen And Not m_clrPickFrame Is Nothing Then
        If m_clrPickFrame.Visible Then m_clrPickFrame.ZOrder 0
    End If
End Sub

Private Function ComputeColumnSummaryInternal(ByVal Col As Long _
                                            , ByVal buildDisplay As Boolean _
                                            , ByRef outDisplay As String) As Variant
    outDisplay = vbNullString
    Dim sType As lbSummaryType: sType = m_cols(Col).SummaryType
    Dim sPrefix As String: sPrefix = m_cols(Col).SummaryText
    If sType = lbSumNone Then
        ComputeColumnSummaryInternal = Empty
        Exit Function
    End If
    If sType = lbSumCustom Then
        outDisplay = sPrefix
        ComputeColumnSummaryInternal = sPrefix
        Exit Function
    End If
    '
    Dim cType As lbColumnType: cType = m_cols(Col).ColType
    Dim v As Long, rv As Variant, vt As VbVarType
    Dim nonBlankCnt As Long, numCnt As Long
    Dim sumVal As Double, minVal As Double, maxVal As Double, curNum As Double
    '
    If sType = lbSumCount And cType = lbColCheckBox Then
        For v = 0 To m_viewCount - 1
            rv = m_data(Col, m_viewMap(v))
            If Not IsError(rv) Then
                If VarType(rv) = vbBoolean Or IsNumeric(rv) Then
                    If CBool(rv) Then nonBlankCnt = nonBlankCnt + 1
                End If
            End If
        Next v
        ComputeColumnSummaryInternal = nonBlankCnt
        If buildDisplay Then outDisplay = sPrefix & Format$(nonBlankCnt, "#,##0")
        Exit Function
    End If
    '
    For v = 0 To m_viewCount - 1
        rv = m_data(Col, m_viewMap(v))
        If IsNonBlankCellValue(rv, cType) Then
            nonBlankCnt = nonBlankCnt + 1
            If sType <> lbSumCount Then
                If TryExtractAggregateNumber(rv, cType, curNum) Then
                    If numCnt = 0 Then
                        minVal = curNum
                        maxVal = curNum
                    Else
                        If curNum < minVal Then minVal = curNum
                        If curNum > maxVal Then maxVal = curNum
                    End If
                    numCnt = numCnt + 1
                    sumVal = sumVal + curNum
                End If
            End If
        End If
    Next v
    '
    Select Case sType
        Case lbSumSum
            ComputeColumnSummaryInternal = sumVal
            If buildDisplay Then outDisplay = sPrefix & FormatAggregateNumber(sumVal, Col)
        Case lbSumAverage
            If numCnt > 0 Then
                Dim avgV As Double: avgV = sumVal / CDbl(numCnt)
                ComputeColumnSummaryInternal = avgV
                If buildDisplay Then outDisplay = sPrefix & FormatAggregateNumber(avgV, Col)
            Else
                ComputeColumnSummaryInternal = Empty
                If buildDisplay Then outDisplay = sPrefix & "-"
            End If
        Case lbSumCount
            ComputeColumnSummaryInternal = nonBlankCnt
            If buildDisplay Then outDisplay = sPrefix & Format$(nonBlankCnt, "#,##0")
        Case lbSumCountNumbers
            ComputeColumnSummaryInternal = numCnt
            If buildDisplay Then outDisplay = sPrefix & Format$(numCnt, "#,##0")
        Case lbSumMin
            If numCnt > 0 Then
                ComputeColumnSummaryInternal = minVal
                If buildDisplay Then outDisplay = sPrefix & FormatAggregateNumber(minVal, Col)
            Else
                ComputeColumnSummaryInternal = Empty
                If buildDisplay Then outDisplay = sPrefix & "-"
            End If
        Case lbSumMax
            If numCnt > 0 Then
                ComputeColumnSummaryInternal = maxVal
                If buildDisplay Then outDisplay = sPrefix & FormatAggregateNumber(maxVal, Col)
            Else
                ComputeColumnSummaryInternal = Empty
                If buildDisplay Then outDisplay = sPrefix & "-"
            End If
    End Select
End Function

Private Sub RefreshSummaryRow()
    If Not m_isInitialized Or Not m_showSummaryRow Then Exit Sub
    If Not m_summaryBuilt Then Exit Sub
    '
    EnsureSummaryColumnControls
    Dim sumTxtTop As Single: sumTxtTop = SnapY(MaxSng(0!, (m_summaryHeight - m_measuredTextHeight) / 2!))
    Dim lblH As Single: lblH = MaxSng(36!, m_cellLabelHeightPt)
    Dim c As Long, capStr As String
    '
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! And m_cols(c).SummaryType <> lbSumNone And c < m_summaryColCap Then
            If Not m_summaryLabels(c) Is Nothing Then
                ComputeColumnSummaryInternal c, True, capStr
                With m_summaryLabels(c)
                    MoveControlIfNeeded m_summaryLabels(c), m_cols(c).TextLeftPt, sumTxtTop, m_cols(c).TextWidthPt, lblH
                    If .Caption <> capStr Then .Caption = capStr
                    If .TextAlign <> m_cols(c).Align Then .TextAlign = m_cols(c).Align
                    If .ForeColor <> m_headerForeColor Then .ForeColor = m_headerForeColor
                    If Not .Visible Then .Visible = True
                End With
            End If
        ElseIf c < m_summaryColCap Then
            If Not m_summaryLabels(c) Is Nothing Then
                If m_summaryLabels(c).Visible Then m_summaryLabels(c).Visible = False
            End If
        End If
    Next c
    '
    If m_summaryZOrderDirty Then RebuildSummaryZOrderStack
End Sub

'===============================================================================
' Excel-Style Unified Filter Dropdown: Values Checklist + Number/Date/Text Filters
' (Hosted as 1st-Level Sibling Frames on m_hostFrame for Clean HWND Z-Order)
'===============================================================================
' Uses Weight (VT_I2: 400/700) and late-bound VT_I4 (0&/-1&) to bypass 64-bit FM20.DLL's
' broken VT_BOOL stack-VARIANT upper-word check on MSForms.NewFont!
Private Sub SetFontBoldSafe(ByVal fnt As MSForms.NewFont, ByVal wantBold As Boolean)
    If fnt Is Nothing Then Exit Sub
    Dim wantW As Integer: wantW = IIf(wantBold, 700, 400)
    If fnt.Weight <> wantW Then fnt.Weight = wantW
End Sub

Private Sub SetFontItalicSafe(ByVal fntObj As Object, ByVal wantItalic As Boolean)
    If fntObj Is Nothing Then Exit Sub
    If CBool(fntObj.Italic) <> wantItalic Then fntObj.Italic = CLng(wantItalic)
End Sub

Private Sub ApplyFontFlagsSafe(ByVal fnt As MSForms.NewFont _
                             , ByVal wantBold As Boolean _
                             , ByVal wantItalic As Boolean _
                             , ByVal wantUnderline As Boolean _
                             , ByVal wantStrike As Boolean)
    If fnt Is Nothing Then Exit Sub
    Dim wantW As Integer: wantW = IIf(wantBold, 700, 400)
    If fnt.Weight <> wantW Then fnt.Weight = wantW
    Dim chgI As Boolean: chgI = (CBool(fnt.Italic) <> wantItalic)
    Dim chgU As Boolean: chgU = (CBool(fnt.Underline) <> wantUnderline)
    Dim chgS As Boolean: chgS = (CBool(fnt.Strikethrough) <> wantStrike)
    If chgI Or chgU Or chgS Then
        Dim fntObj As Object: Set fntObj = fnt
        If chgI Then fntObj.Italic = CLng(wantItalic)
        If chgU Then fntObj.Underline = CLng(wantUnderline)
        If chgS Then fntObj.Strikethrough = CLng(wantStrike)
    End If
End Sub

' Creates only the vertically scrollable FltDropList shell upfront (2 controls)
' so UserForm-level scroll hooks (e.g. EnableMouseScroll) register it at Init time;
' non-scrolling dropdown Frames (Top, Bot, Cond, OpMenu) and interior controls are lazy!
Private Sub BuildFilterDropdownShells()
    Dim dropBd As Long: dropBd = RGB(148, 163, 184)
    '
    Set m_fltDropListFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "FltDropList", False)
    With m_fltDropListFrame
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = dropBd
        .SpecialEffect = fmSpecialEffectFlat
        .ScrollBars = fmScrollBarsVertical
        .BackColor = RGB(255, 255, 255)
        .TabStop = False
    End With
    Set m_fltDropListOverlay = CreateHitOverlay(m_fltDropListFrame, m_ctlPrefix & "FltListHit")
    '
    m_fltDropBuilt = False
    m_fltDropCondBuilt = False
End Sub

Private Sub EnsureFilterDropdownChrome()
    If Not m_fltDropBuilt Then BuildFilterDropdownChrome
End Sub

Private Sub EnsureFilterCondChrome()
    If Not m_fltDropBuilt Then BuildFilterDropdownChrome
    If Not m_fltDropCondBuilt Then BuildFilterCondChrome
End Sub

Private Sub BuildFilterDropdownChrome()
    If m_fltDropBuilt Then Exit Sub
    If m_fltDropListFrame Is Nothing Then BuildFilterDropdownShells
    '
    Dim dropBd As Long: dropBd = RGB(148, 163, 184)
    If m_fltDropTopFrame Is Nothing Then
        Set m_fltDropTopFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "FltDropTop", False)
        With m_fltDropTopFrame
            .Caption = vbNullString
            .BorderStyle = fmBorderStyleSingle
            .BorderColor = dropBd
            .SpecialEffect = fmSpecialEffectFlat
            .ScrollBars = fmScrollBarsNone
            .BackColor = RGB(255, 255, 255)
            .TabStop = False
        End With
        Set m_fltDropTopOverlay = CreateHitOverlay(m_fltDropTopFrame, m_ctlPrefix & "FltTopHit")
    End If
    If m_fltDropBotFrame Is Nothing Then
        Set m_fltDropBotFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "FltDropBot", False)
        With m_fltDropBotFrame
            .Caption = vbNullString
            .BorderStyle = fmBorderStyleSingle
            .BorderColor = dropBd
            .SpecialEffect = fmSpecialEffectFlat
            .ScrollBars = fmScrollBarsNone
            .BackColor = m_footerBackColor
            .TabStop = False
        End With
        Set m_fltDropBotOverlay = CreateHitOverlay(m_fltDropBotFrame, m_ctlPrefix & "FltBotHit")
    End If
    Dim t As Long, i As Long, b As Long
    '
    ' 1. Top Frame: Segmented Mode Tabs ([Values] [Number/Date/Text Filters]) + Search + (Select All)
    For t = 0 To 1
        Set m_fltTabBg(t) = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltTabBg_" & t, True)
        With m_fltTabBg(t)
            .BackStyle = fmBackStyleOpaque
            .BorderStyle = fmBorderStyleSingle
            .Caption = vbNullString
        End With
        Set m_fltTabTxt(t) = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltTabTxt_" & t, True)
        With m_fltTabTxt(t)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .TextAlign = fmTextAlignCenter
            .WordWrap = False
            SyncToolbarFont m_fltTabTxt(t)
        End With
    Next t
    m_fltTabTxt(0).Caption = "Values"
    m_fltTabTxt(1).Caption = "Text Filters"
    '
    Set m_fltDropSearchWrap = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltDSWrap", True)
    With m_fltDropSearchWrap
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = m_selectionColor
        .Caption = vbNullString
    End With
    '
    Set m_fltDropSearchHint = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltDSHint", True)
    With m_fltDropSearchHint
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_footerForeColor
        .Caption = "Search:"
        .WordWrap = False
        SyncToolbarFont m_fltDropSearchHint
    End With
    '
    Set m_fltDropSearch = m_fltDropTopFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "FltDSBox", True)
    With m_fltDropSearch
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .SelectionMargin = False
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .ForeColor = m_foreColor
        .TabStop = False
        SyncToolbarTextBoxFont m_fltDropSearch
    End With
    '
    Set m_fltDropAllBg = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltAllBg", True)
    InitSolidLine m_fltDropAllBg, RGB(255, 255, 255)
    '
    Set m_fltDropAllBox = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltAllBox", True)
    With m_fltDropAllBox
        .BackStyle = fmBackStyleOpaque
        .BackColor = m_selectionColor
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = m_selectionColor
        .Caption = vbNullString
    End With
    '
    Set m_fltDropAllDot = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltAllDot", False)
    InitSolidLine m_fltDropAllDot, m_selectionColor
    '
    Set m_fltDropAllChk = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltAllChk", True)
    InitDropdownCheckGlyph m_fltDropAllChk
    '
    Set m_fltDropAllLbl = m_fltDropTopFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltAllLbl", True)
    With m_fltDropAllLbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_headerForeColor
        .Caption = "(Select All)"
        .WordWrap = False
        SyncToolbarFont m_fltDropAllLbl
        SetFontBoldSafe .Font, True
    End With
    '
    m_fltDropTopOverlay.ZOrder 0
    '
    ' 2. Values Tab Frame: 1 global hover band + 10 virtualized checkbox slots (no per-row bg controls!)
    Set m_fltDropHoverBand = m_fltDropListFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltHov", False)
    InitSolidLine m_fltDropHoverBand, m_hoverColor
    '
    For i = 0 To FLT_DROP_POOL_SIZE - 1
        m_fltDropPool(i).BoundVisIdx = -1
        Set m_fltDropPool(i).ChkBox = m_fltDropListFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltRBox_" & i, False)
        With m_fltDropPool(i).ChkBox
            .BackStyle = fmBackStyleOpaque
            .BackColor = RGB(255, 255, 255)
            .BorderStyle = fmBorderStyleSingle
            .BorderColor = dropBd
            .Caption = vbNullString
        End With
        '
        Set m_fltDropPool(i).ChkMark = m_fltDropListFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltRChk_" & i, False)
        InitDropdownCheckGlyph m_fltDropPool(i).ChkMark
        '
        Set m_fltDropPool(i).TxtLbl = m_fltDropListFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltRTxt_" & i, False)
        With m_fltDropPool(i).TxtLbl
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .ForeColor = m_foreColor
            .WordWrap = False
            SyncToolbarFont m_fltDropPool(i).TxtLbl
        End With
    Next i
    '
    Set m_fltDropEmptyLbl = m_fltDropListFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltEmpty", False)
    With m_fltDropEmptyLbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_footerForeColor
        .TextAlign = fmTextAlignCenter
        .Caption = "No matching values"
        .WordWrap = False
        SyncToolbarFont m_fltDropEmptyLbl
    End With
    '
    m_fltDropListOverlay.ZOrder 0
    '
    ' 3. Bottom Action Bar Frame: Clear | Cancel | OK
    For b = 0 To 2
        Set m_fltDropBtnBg(b) = m_fltDropBotFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltBBg_" & b, True)
        With m_fltDropBtnBg(b)
            .BackStyle = fmBackStyleOpaque
            .BorderStyle = fmBorderStyleSingle
            .Caption = vbNullString
        End With
        Set m_fltDropBtnTxt(b) = m_fltDropBotFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltBTxt_" & b, True)
        With m_fltDropBtnTxt(b)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .TextAlign = fmTextAlignCenter
            .WordWrap = False
            SyncToolbarFont m_fltDropBtnTxt(b)
            SetFontBoldSafe .Font, (b = 2)
        End With
    Next b
    m_fltDropBtnTxt(0).Caption = "Clear"
    m_fltDropBtnTxt(1).Caption = "Cancel"
    m_fltDropBtnTxt(2).Caption = "OK"
    '
    m_fltDropBotOverlay.ZOrder 0
    m_fltDropBuilt = True
End Sub

Private Sub BuildFilterCondChrome()
    If m_fltDropCondBuilt Then Exit Sub
    If m_fltDropListFrame Is Nothing Then BuildFilterDropdownShells
    Dim dropBd As Long: dropBd = RGB(148, 163, 184)
    If m_fltDropCondFrame Is Nothing Then
        Set m_fltDropCondFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "FltDropCond", False)
        With m_fltDropCondFrame
            .Caption = vbNullString
            .BorderStyle = fmBorderStyleSingle
            .BorderColor = dropBd
            .SpecialEffect = fmSpecialEffectFlat
            .ScrollBars = fmScrollBarsNone
            .BackColor = RGB(255, 255, 255)
            .TabStop = False
        End With
        Set m_fltDropCondOverlay = CreateHitOverlay(m_fltDropCondFrame, m_ctlPrefix & "FltCondHit")
    End If
    If m_fltOpMenuFrame Is Nothing Then
        Set m_fltOpMenuFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "FltOpMenu", False)
        With m_fltOpMenuFrame
            .Caption = vbNullString
            .BorderStyle = fmBorderStyleSingle
            .BorderColor = RGB(100, 116, 139)
            .SpecialEffect = fmSpecialEffectFlat
            .ScrollBars = fmScrollBarsNone
            .BackColor = RGB(255, 255, 255)
            .TabStop = False
        End With
        Set m_fltOpMenuOverlay = CreateHitOverlay(m_fltOpMenuFrame, m_ctlPrefix & "FltOpHit")
    End If
    Dim subBd As Long: subBd = RGB(203, 213, 225)
    Dim i As Long
    '
    ' Custom Filter Tab Frame: Excel-Style 2-Clause Operator Builder (And / Or)
    Set m_fltCondTitleLbl = m_fltDropCondFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltCTitle", True)
    With m_fltCondTitleLbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_headerForeColor
        .WordWrap = False
        SyncToolbarFont m_fltCondTitleLbl
        SetFontBoldSafe .Font, True
    End With
    '
    InitDropdownComboVisual m_fltDropCondFrame, m_ctlPrefix & "FltOp1", m_fltOp1Bg, m_fltOp1Txt, m_fltOp1Arr, subBd
    '
    Set m_fltVal1Box = m_fltDropCondFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "FltVal1", True)
    InitCondValueTextBox m_fltVal1Box, m_selectionColor
    '
    InitJoinPillVisual m_fltDropCondFrame, m_ctlPrefix & "FltAnd", "And", m_fltAndBg, m_fltAndTxt
    InitJoinPillVisual m_fltDropCondFrame, m_ctlPrefix & "FltOr", "Or", m_fltOrBg, m_fltOrTxt
    '
    InitDropdownComboVisual m_fltDropCondFrame, m_ctlPrefix & "FltOp2", m_fltOp2Bg, m_fltOp2Txt, m_fltOp2Arr, subBd
    '
    Set m_fltVal2Box = m_fltDropCondFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "FltVal2", True)
    InitCondValueTextBox m_fltVal2Box, subBd
    '
    m_fltDropCondOverlay.ZOrder 0
    '
    ' Floating Operator Menu Frame: 2 shared bands (Sel + Hover) + 9 transparent text items
    Set m_fltOpSelBand = m_fltOpMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltOpSel", False)
    InitSolidLine m_fltOpSelBand, RGB(239, 246, 255)
    Set m_fltOpHoverBand = m_fltOpMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltOpHov", False)
    InitSolidLine m_fltOpHoverBand, m_hoverColor
    '
    For i = 0 To FLT_OP_MAX_ITEMS - 1
        Set m_fltOpItemTxt(i) = m_fltOpMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FltOpITxt_" & i, False)
        With m_fltOpItemTxt(i)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .ForeColor = m_foreColor
            .WordWrap = False
            SyncToolbarFont m_fltOpItemTxt(i)
        End With
    Next i
    '
    m_fltOpMenuOverlay.ZOrder 0
    m_fltDropCondBuilt = True
End Sub

Private Sub InitDropdownComboVisual(ByVal parentFr As MSForms.Frame _
                                  , ByVal baseName As String _
                                  , ByRef outBg As MSForms.Label _
                                  , ByRef outTxt As MSForms.Label _
                                  , ByRef outArr As MSForms.Label _
                                  , ByVal bdColor As Long)
    Set outBg = parentFr.Controls.Add(PROG_LABEL, baseName & "Bg", True)
    With outBg
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(248, 250, 252)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = bdColor
        .Caption = vbNullString
    End With
    '
    Set outTxt = parentFr.Controls.Add(PROG_LABEL, baseName & "Txt", True)
    With outTxt
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_foreColor
        .WordWrap = False
        SyncToolbarFont outTxt
    End With
    '
    Set outArr = parentFr.Controls.Add(PROG_LABEL, baseName & "Arr", True)
    With outArr
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = m_headerForeColor
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        SyncSortArrowFont outArr
        #If Mac Then
            .Caption = "v"
        #Else
            .Caption = ChrW$(&H25BC)
        #End If
    End With
End Sub

Private Sub InitJoinPillVisual(ByVal parentFr As MSForms.Frame _
                             , ByVal baseName As String _
                             , ByRef capText As String _
                             , ByRef outBg As MSForms.Label _
                             , ByRef outTxt As MSForms.Label)
    Set outBg = parentFr.Controls.Add(PROG_LABEL, baseName & "Bg", True)
    With outBg
        .BackStyle = fmBackStyleOpaque
        .BorderStyle = fmBorderStyleSingle
        .Caption = vbNullString
    End With
    '
    Set outTxt = parentFr.Controls.Add(PROG_LABEL, baseName & "Txt", True)
    With outTxt
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .Caption = capText
        .WordWrap = False
        SyncToolbarFont outTxt
    End With
End Sub

Private Sub InitCondValueTextBox(ByVal tb As MSForms.TextBox, ByVal bdColor As Long)
    With tb
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = bdColor
        .SpecialEffect = fmSpecialEffectFlat
        .SelectionMargin = False
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .ForeColor = m_foreColor
        .TabStop = False
        SyncToolbarTextBoxFont tb
    End With
End Sub

' Uses Weight (400/700) and VT_I4 flags so 64-bit FM20.DLL never corrupts Bold/Strikethrough!
Private Sub InitDropdownCheckGlyph(ByVal lbl As MSForms.Label)
    If lbl Is Nothing Then Exit Sub
    Dim chkFontSz As Single: chkFontSz = ClampSng(m_fontSize - 1.5!, 7.5!, 9!)
    With lbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = RGB(255, 255, 255)
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        #If Mac Then
            If .Font.Name <> m_fontName Then .Font.Name = m_fontName
            If Abs(.Font.Size - chkFontSz) > 0.05! Then .Font.Size = chkFontSz
            ApplyFontFlagsSafe .Font, True, False, False, False
            .Caption = "x"
        #Else
            If .Font.Name <> "Segoe UI Symbol" Then .Font.Name = "Segoe UI Symbol"
            If Abs(.Font.Size - chkFontSz) > 0.05! Then .Font.Size = chkFontSz
            ApplyFontFlagsSafe .Font, False, False, False, False
            .Caption = ChrW$(UNICODE_HEAVY_CHECK)
        #End If
    End With
End Sub

Private Sub SyncToolbarTextBoxFont(ByVal tb As MSForms.TextBox)
    If tb Is Nothing Then Exit Sub
    With tb.Font
        If .Name <> m_fontName Then .Name = m_fontName
        If Abs(.Size - 8.25!) > 0.05! Then .Size = 8.25!
    End With
    ApplyFontFlagsSafe tb.Font, False, False, False, False
End Sub

Private Sub SyncFilterDropdownFonts()
    If Not m_fltDropBuilt Or m_fltDropTopFrame Is Nothing Then Exit Sub
    Dim i As Long
    For i = 0 To 1
        SyncToolbarFont m_fltTabTxt(i)
        SetFontBoldSafe m_fltTabTxt(i).Font, (i = m_fltActiveTab)
    Next i
    SyncToolbarFont m_fltDropSearchHint
    SyncToolbarTextBoxFont m_fltDropSearch
    InitDropdownCheckGlyph m_fltDropAllChk
    SyncToolbarFont m_fltDropAllLbl
    SetFontBoldSafe m_fltDropAllLbl.Font, True
    SyncToolbarFont m_fltDropEmptyLbl
    For i = 0 To FLT_DROP_POOL_SIZE - 1
        InitDropdownCheckGlyph m_fltDropPool(i).ChkMark
        SyncToolbarFont m_fltDropPool(i).TxtLbl
    Next i
    '
    If m_fltDropCondBuilt Then
        SyncToolbarFont m_fltCondTitleLbl
        SetFontBoldSafe m_fltCondTitleLbl.Font, True
        SyncToolbarFont m_fltOp1Txt
        SyncSortArrowFont m_fltOp1Arr
        SyncToolbarTextBoxFont m_fltVal1Box
        SyncToolbarFont m_fltAndTxt
        SyncToolbarFont m_fltOrTxt
        SyncToolbarFont m_fltOp2Txt
        SyncSortArrowFont m_fltOp2Arr
        SyncToolbarTextBoxFont m_fltVal2Box
        PaintFilterCondPanel
        '
        For i = 0 To FLT_OP_MAX_ITEMS - 1
            SyncToolbarFont m_fltOpItemTxt(i)
        Next i
    End If
    '
    For i = 0 To 2
        SyncToolbarFont m_fltDropBtnTxt(i)
        SetFontBoldSafe m_fltDropBtnTxt(i).Font, (i = 2)
    Next i
End Sub

Private Sub SyncFilterDropdownThemeColors()
    If Not m_fltDropBuilt Or m_fltDropTopFrame Is Nothing Then Exit Sub
    If m_fltDropBotFrame.BackColor <> m_footerBackColor Then m_fltDropBotFrame.BackColor = m_footerBackColor
    If m_fltDropSearchWrap.BorderColor <> m_selectionColor Then m_fltDropSearchWrap.BorderColor = m_selectionColor
    If m_fltDropSearchHint.ForeColor <> m_footerForeColor Then m_fltDropSearchHint.ForeColor = m_footerForeColor
    If m_fltDropSearch.ForeColor <> m_foreColor Then m_fltDropSearch.ForeColor = m_foreColor
    If m_fltDropAllDot.BackColor <> m_selectionColor Then m_fltDropAllDot.BackColor = m_selectionColor
    If m_fltDropAllLbl.ForeColor <> m_headerForeColor Then m_fltDropAllLbl.ForeColor = m_headerForeColor
    If m_fltDropEmptyLbl.ForeColor <> m_footerForeColor Then m_fltDropEmptyLbl.ForeColor = m_footerForeColor
    If m_fltDropHoverBand.BackColor <> m_hoverColor Then m_fltDropHoverBand.BackColor = m_hoverColor
    Dim i As Long
    For i = 0 To FLT_DROP_POOL_SIZE - 1
        If m_fltDropPool(i).TxtLbl.ForeColor <> m_foreColor Then m_fltDropPool(i).TxtLbl.ForeColor = m_foreColor
    Next i
    If m_fltDropCondBuilt Then
        If m_fltCondTitleLbl.ForeColor <> m_headerForeColor Then m_fltCondTitleLbl.ForeColor = m_headerForeColor
        If m_fltVal1Box.ForeColor <> m_foreColor Then m_fltVal1Box.ForeColor = m_foreColor
        If m_fltVal2Box.ForeColor <> m_foreColor Then m_fltVal2Box.ForeColor = m_foreColor
        If m_fltOp1Arr.ForeColor <> m_headerForeColor Then m_fltOp1Arr.ForeColor = m_headerForeColor
        If m_fltOp2Arr.ForeColor <> m_headerForeColor Then m_fltOp2Arr.ForeColor = m_headerForeColor
        If m_fltOpHoverBand.BackColor <> m_hoverColor Then m_fltOpHoverBand.BackColor = m_hoverColor
    End If
End Sub

Private Function DetectColumnFilterKind(ByVal Col As Long) As ColFilterDataKind
    If m_cols(Col).ColType = lbColCheckBox Then
        DetectColumnFilterKind = cfkBoolean
        Exit Function
    ElseIf m_cols(Col).ColType = lbColDataBar Then
        DetectColumnFilterKind = cfkNumber
        Exit Function
    ElseIf m_cols(Col).ColType = lbColColorBadge Then
        DetectColumnFilterKind = cfkText
        Exit Function
    End If
    '
    Dim r As Long, checked As Long
    Dim numCnt As Long, dateCnt As Long, boolCnt As Long, strCnt As Long
    Dim v As Variant, vt As Long, s As String
    '
    For r = 0 To m_totalRows - 1
        v = m_data(Col, r)
        If Not IsEmpty(v) And Not IsNull(v) Then
            vt = VarType(v)
            Select Case vt
                Case vbError
                    GoTo NextSampleRow
                Case vbBoolean
                    boolCnt = boolCnt + 1
                Case vbDate
                    dateCnt = dateCnt + 1
                Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte, 20
                    numCnt = numCnt + 1
                Case vbString
                    s = Trim$(CStr(v))
                    If LenB(s) = 0 Then GoTo NextSampleRow
                    If IsNumeric(s) And Not (s Like "*[DdEe]*") Then
                        numCnt = numCnt + 1
                    ElseIf IsDate(s) Then
                        dateCnt = dateCnt + 1
                    Else
                        strCnt = strCnt + 1
                    End If
                Case Else
                    strCnt = strCnt + 1
            End Select
            checked = checked + 1
            If checked >= 64 Then Exit For
        End If
NextSampleRow:
    Next r
    '
    If strCnt > 0 Then
        DetectColumnFilterKind = cfkText
    ElseIf dateCnt > 0 And numCnt = 0 Then
        DetectColumnFilterKind = cfkDate
    ElseIf numCnt > 0 Then
        DetectColumnFilterKind = cfkNumber
    ElseIf boolCnt > 0 Then
        DetectColumnFilterKind = cfkBoolean
    Else
        Dim fmtLow As String: fmtLow = LCase$(m_cols(Col).NumberFormat)
        If InStr(1, fmtLow, "yy", vbBinaryCompare) > 0 Or InStr(1, fmtLow, "dd", vbBinaryCompare) > 0 Then
            DetectColumnFilterKind = cfkDate
        ElseIf InStr(1, fmtLow, "0", vbBinaryCompare) > 0 Or InStr(1, fmtLow, "#", vbBinaryCompare) > 0 Then
            DetectColumnFilterKind = cfkNumber
        Else
            DetectColumnFilterKind = cfkText
        End If
    End If
End Function

Private Function FilterKindTabCaption(ByVal dKind As ColFilterDataKind) As String
    Select Case dKind
        Case cfkNumber: FilterKindTabCaption = "Number Filters"
        Case cfkDate:   FilterKindTabCaption = "Date Filters"
        Case Else:      FilterKindTabCaption = "Text Filters"
    End Select
End Function

Private Function DefaultPrimaryOp(ByVal dKind As ColFilterDataKind) As CondOpCode
    Select Case dKind
        Case cfkNumber, cfkDate
            DefaultPrimaryOp = copEquals
        Case Else
            DefaultPrimaryOp = copContains
    End Select
End Function

Private Function GetCondOpDisplayLabel(ByVal dKind As ColFilterDataKind, ByVal op As CondOpCode) As String
    Select Case op
        Case copNone:          GetCondOpDisplayLabel = "(None)"
        Case copEquals:        GetCondOpDisplayLabel = "Equals"
        Case copNotEquals:     GetCondOpDisplayLabel = "Does Not Equal"
        Case copGreater:       GetCondOpDisplayLabel = IIf(dKind = cfkDate, "After", "Greater Than")
        Case copGreaterEq:     GetCondOpDisplayLabel = IIf(dKind = cfkDate, "On Or After", "Greater Than Or Equal To")
        Case copLess:          GetCondOpDisplayLabel = IIf(dKind = cfkDate, "Before", "Less Than")
        Case copLessEq:        GetCondOpDisplayLabel = IIf(dKind = cfkDate, "On Or Before", "Less Than Or Equal To")
        Case copContains:      GetCondOpDisplayLabel = "Contains"
        Case copNotContains:   GetCondOpDisplayLabel = "Does Not Contain"
        Case copBeginsWith:    GetCondOpDisplayLabel = "Begins With"
        Case copNotBeginsWith: GetCondOpDisplayLabel = "Does Not Begin With"
        Case copEndsWith:      GetCondOpDisplayLabel = "Ends With"
        Case copNotEndsWith:   GetCondOpDisplayLabel = "Does Not End With"
        Case copBetweenPreset: GetCondOpDisplayLabel = "Between..."
        Case Else:             GetCondOpDisplayLabel = "Equals"
    End Select
End Function

Private Function FormatSingleClauseSummary(ByVal dKind As ColFilterDataKind _
                                         , ByVal op As CondOpCode _
                                         , ByRef rawVal As String) As String
    Dim v As String: v = Trim$(rawVal)
    Select Case op
        Case copEquals:        FormatSingleClauseSummary = "= " & v
        Case copNotEquals:     FormatSingleClauseSummary = "<> " & v
        Case copGreater:       FormatSingleClauseSummary = IIf(dKind = cfkDate, "After ", "> ") & v
        Case copGreaterEq:     FormatSingleClauseSummary = ">= " & v
        Case copLess:          FormatSingleClauseSummary = IIf(dKind = cfkDate, "Before ", "< ") & v
        Case copLessEq:        FormatSingleClauseSummary = "<= " & v
        Case copContains:      FormatSingleClauseSummary = "Contains " & v
        Case copNotContains:   FormatSingleClauseSummary = "!Contains " & v
        Case copBeginsWith:    FormatSingleClauseSummary = "Begins " & v
        Case copNotBeginsWith: FormatSingleClauseSummary = "!Begins " & v
        Case copEndsWith:      FormatSingleClauseSummary = "Ends " & v
        Case copNotEndsWith:   FormatSingleClauseSummary = "!Ends " & v
        Case Else:             FormatSingleClauseSummary = v
    End Select
End Function

Private Sub OpenFilterDropdown(ByVal Col As Long)
    If Col < 0 Or Col >= m_colCount Or Not m_showHeaders Or Not m_showFilters Then Exit Sub
    If m_inputState.Active Then CancelActiveInput True
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    SetSearchFocused False
    EnsureFilterDropdownChrome
    SyncFilterDropdownThemeColors
    CloseFilterOpMenu
    '
    If Not m_cols(Col).IsFrozen Then EnsureVisible -1, Col
    '
    m_fltDropMode = dpmFilter
    m_fltDropCol = Col
    m_fltDropHoverVis = -1
    m_fltDropHoverBtn = -1
    m_fltHoverTab = -1
    m_fltHoverCondHit = -1
    m_fltDropItemH = SnapY(17.25!)
    m_fltDropEmptyLbl.Caption = "No matching values"
    m_fltDropBtnTxt(0).Caption = "Clear"
    m_fltDropBtnTxt(1).Caption = "Cancel"
    m_fltDropBtnTxt(2).Caption = "OK"
    '
    m_fltDataKind = DetectColumnFilterKind(Col)
    m_fltShowTabs = (m_fltDataKind <> cfkBoolean)
    If m_fltShowTabs Then
        m_fltTabTxt(1).Caption = FilterKindTabCaption(m_fltDataKind)
    End If
    '
    CollectDistinctColumnItems Col
    '
    m_suppressFltSearch = True
    m_fltDropSearch.Value = vbNullString
    If m_cols(Col).HasCondFilter And m_fltShowTabs Then
        EnsureFilterCondChrome
        SyncFilterDropdownThemeColors
        m_fltDraftOp1 = m_cols(Col).CondOp1
        If m_fltDraftOp1 = copNone Then m_fltDraftOp1 = DefaultPrimaryOp(m_fltDataKind)
        m_fltVal1Box.Value = m_cols(Col).CondVal1
        m_fltDraftJoinOr = m_cols(Col).CondJoinOr
        m_fltDraftOp2 = m_cols(Col).CondOp2
        m_fltVal2Box.Value = m_cols(Col).CondVal2
        m_fltActiveTab = 1
    Else
        m_fltDraftOp1 = DefaultPrimaryOp(m_fltDataKind)
        m_fltDraftJoinOr = False
        m_fltDraftOp2 = copNone
        If m_fltDropCondBuilt Then
            m_fltVal1Box.Value = vbNullString
            m_fltVal2Box.Value = vbNullString
        End If
        m_fltActiveTab = 0
    End If
    m_suppressFltSearch = False
    '
    If m_fltDropCondBuilt Then
        Dim colHdr As String: colHdr = Trim$(m_cols(Col).Header)
        If LenB(colHdr) = 0 Then colHdr = "Col " & CStr(Col + 1)
        m_fltCondTitleLbl.Caption = "Show rows where " & colHdr & ":"
    End If
    '
    RebuildFilterDropView
    '
    ' Compute anchor & clamped bounds inside m_hostFrame (directly beneath the column header!)
    Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
    Dim showTools As Boolean: showTools = (m_showToolbar And m_toolbarItems <> lbToolNone)
    Dim hdrTop As Single: hdrTop = SnapY(IIf(showTools, m_toolbarHeight + m_linePtY, 0!))
    m_fltDropAnchorY = SnapY(hdrTop + m_headerHeight)
    '
    Dim colHostX As Single
    If m_cols(Col).IsFrozen Then
        colHostX = m_cols(Col).Left
    Else
        Dim freezeSplitW As Single: freezeSplitW = IIf(HasFrozenDataColumns(), SnapX(1.5!), 0!)
        colHostX = SnapX(m_frozenWidthPt + freezeSplitW + m_cols(Col).Left - m_bodyFrame.ScrollLeft)
    End If
    '
    Dim maxFitW As Single: maxFitW = MaxSng(72!, hostInW - 4.5!)
    Dim minDropW As Single: minDropW = MinSng(IIf(m_fltShowTabs, 174!, 136!), maxFitW)
    m_fltDropWidth = SnapX(ClampSng(MaxSng(m_cols(Col).Width, minDropW), MinSng(132!, maxFitW), maxFitW))
    m_fltDropAnchorX = SnapX(ClampSng(colHostX, 1.5!, MaxSng(1.5!, hostInW - m_fltDropWidth - 1.5!)))
    '
    m_fltDropOpen = True
    LayoutFilterDropdownFrames True
    RefreshHeadersAndFilters
End Sub

Private Sub LayoutFilterDropdownFrames(ByVal setInitialFocus As Boolean)
    If Not m_fltDropOpen Then Exit Sub
    CloseFilterOpMenu
    '
    Dim hostInH As Single: hostInH = m_hostFrame.InsideHeight
    Dim dropLeft As Single: dropLeft = m_fltDropAnchorX
    Dim dropW As Single: dropW = m_fltDropWidth
    Dim anchorY As Single: anchorY = m_fltDropAnchorY
    '
    Dim tabBandH As Single: tabBandH = IIf(m_fltShowTabs, SnapY(21.75!), 0!)
    Dim topH As Single
    If m_fltActiveTab = 0 Then
        topH = SnapY(tabBandH + 43.5!)
    Else
        topH = SnapY(MaxSng(25.5!, tabBandH + 4.5!))
    End If
    Dim botH As Single: botH = SnapY(24.75!)
    '
    Dim midH As Single
    Dim fullCondH As Single: fullCondH = SnapY(123!)
    Dim availBelow As Single: availBelow = hostInH - anchorY - 3!
    '
    If m_fltActiveTab = 0 Then
        Dim maxMidFit As Single: maxMidFit = MaxSng(SnapY(24!), hostInH - topH - botH - 3!)
        Dim maxListH As Single
        maxListH = SnapY(ClampSng(availBelow - topH - botH + m_linePtY * 2!, 34.5!, m_fltDropItemH * 8! + 3!))
        Dim wantRows As Long: wantRows = MaxLng(2, MinLng(8, m_fltDropVisCount))
        midH = SnapY(MinSng(maxListH, CSng(wantRows) * m_fltDropItemH + 2.25!))
        If midH < SnapY(34.5!) Then midH = SnapY(34.5!)
        If midH > maxMidFit Then midH = SnapY(maxMidFit)
    Else
        Dim maxCondFit As Single: maxCondFit = MaxSng(SnapY(28!), hostInH - topH - botH - 3!)
        midH = SnapY(MinSng(fullCondH, maxCondFit))
    End If
    '
    If anchorY + topH + midH + botH > hostInH - 1.5! Then
        anchorY = SnapY(MaxSng(1.5!, hostInH - topH - midH - botH - 1.5!))
    End If
    '
    ' 1. Layout Top Frame (Mode Tabs + optional Search & Select All)
    m_fltDropTopFrame.Move dropLeft, anchorY, dropW, topH
    Dim topInW As Single: topInW = MaxSng(48!, m_fltDropTopFrame.InsideWidth)
    Dim topInH As Single: topInH = MaxSng(18!, m_fltDropTopFrame.InsideHeight)
    '
    If m_fltShowTabs Then
        Dim tabTop As Single: tabTop = SnapY(4.5!)
        Dim tabH As Single: tabH = SnapY(16.5!)
        Dim tabGap As Single: tabGap = SnapX(3.75!)
        Dim tabsTotalW As Single: tabsTotalW = MaxSng(40!, SnapX(topInW - 9!))
        m_fltTabLeft(0) = SnapX(4.5!)
        m_fltTabW(0) = SnapX(ClampSng(tabsTotalW * 0.36!, 45!, 63!))
        m_fltTabLeft(1) = SnapX(m_fltTabLeft(0) + m_fltTabW(0) + tabGap)
        m_fltTabW(1) = MaxSng(48!, SnapX(topInW - 4.5! - m_fltTabLeft(1)))
        '
        Dim t As Long
        For t = 0 To 1
            m_fltTabBg(t).Move m_fltTabLeft(t), tabTop, m_fltTabW(t), tabH
            m_fltTabBg(t).Visible = True
            m_fltTabTxt(t).Move m_fltTabLeft(t), SnapY(tabTop + 2.25!), m_fltTabW(t), 12!
            m_fltTabTxt(t).Visible = True
            m_fltTabTxt(t).ZOrder 0
        Next t
        PaintFilterDropTabs
    Else
        m_fltTabBg(0).Visible = False: m_fltTabTxt(0).Visible = False
        m_fltTabBg(1).Visible = False: m_fltTabTxt(1).Visible = False
    End If
    '
    If m_fltActiveTab = 0 Then
        Dim sngTop As Single: sngTop = SnapY(tabBandH + 4.5!)
        Dim sWrapH As Single: sWrapH = SnapY(18!)
        m_fltDropSearchWrap.Move SnapX(4.5!), sngTop, SnapX(topInW - 9!), sWrapH
        m_fltDropSearchWrap.BorderColor = m_selectionColor
        m_fltDropSearchWrap.Visible = True
        '
        m_fltDropSearchHint.Move SnapX(8.25!), SnapY(sngTop + 3.75!), SnapX(28.5!), 18!
        m_fltDropSearchHint.Visible = True
        m_fltDropSearchHint.ZOrder 0
        '
        m_fltDropSearch.Move SnapX(37.5!), SnapY(sngTop + 2.25!), MaxSng(18!, SnapX(topInW - 43.5!)), SnapY(15!)
        m_fltDropSearch.Visible = True
        '
        Dim allRowTop As Single: allRowTop = SnapY(tabBandH + 24.75!)
        Dim allRowH As Single: allRowH = SnapY(17.25!)
        Dim boxSz As Single: boxSz = SnapX(ClampSng(m_measuredTextHeight - 1.5!, 9!, 12!))
        Dim boxTop As Single: boxTop = SnapY(allRowTop + (allRowH - boxSz) / 2!)
        Dim dotIn As Single: dotIn = SnapX(2.25!)
        Dim chkH As Single: chkH = MaxSng(36!, m_cellLabelHeightPt)
        '
        m_fltDropAllBg.Move 0!, allRowTop, topInW, allRowH
        m_fltDropAllBg.Visible = True
        m_fltDropAllBox.Move SnapX(6!), boxTop, boxSz, boxSz
        m_fltDropAllBox.Visible = True
        m_fltDropAllDot.Move SnapX(6! + dotIn), SnapY(boxTop + dotIn), MaxSng(3!, boxSz - dotIn * 2!), MaxSng(3!, boxSz - dotIn * 2!)
        #If Mac Then
            m_fltDropAllChk.Move SnapX(6! - 3!), boxTop, boxSz + 6!, chkH
        #Else
            m_fltDropAllChk.Move SnapX(6! - 3! + m_pxToPtX), boxTop, boxSz + 6!, chkH
        #End If
        m_fltDropAllLbl.Move SnapX(6! + boxSz + 4.5!), SnapY(allRowTop + 2.25!), MaxSng(20!, topInW - (6! + boxSz + 7.5!)), 18!
        m_fltDropAllLbl.Visible = True
        '
        m_fltDropTopOverlay.Move 0!, 0!, topInW, topInH
        UpdateSelectAllVisual
        m_fltDropSearch.ZOrder 0
    Else
        m_fltDropSearchWrap.Visible = False
        m_fltDropSearchHint.Visible = False
        m_fltDropSearch.Visible = False
        m_fltDropAllBg.Visible = False
        m_fltDropAllBox.Visible = False
        m_fltDropAllDot.Visible = False
        m_fltDropAllChk.Visible = False
        m_fltDropAllLbl.Visible = False
        '
        m_fltDropTopOverlay.Move 0!, 0!, topInW, topInH
        m_fltDropTopOverlay.ZOrder 0
    End If
    '
    ' 2. Layout Middle Frame (Values Checklist OR Custom Condition Panel)
    Dim midTop As Single: midTop = SnapY(anchorY + topH - m_linePtY)
    If m_fltActiveTab = 0 Then
        If Not m_fltDropCondFrame Is Nothing Then m_fltDropCondFrame.Visible = False
        m_fltDropListFrame.Move dropLeft, midTop, dropW, midH
        UpdateFilterDropScrollBar
        m_fltDropScrollCarry = 0!
        m_inFltDropScrollSync = True
        m_fltDropListFrame.ScrollTop = 0!
        m_inFltDropScrollSync = False
        InvalidateFilterDropPool
        RenderFilterDropList 0!
    Else
        EnsureFilterCondChrome
        m_fltDropListFrame.Visible = False
        m_fltDropCondFrame.Move dropLeft, midTop, dropW, midH
        If fullCondH > m_fltDropCondFrame.InsideHeight + 0.5! Then
            m_fltDropCondFrame.ScrollBars = fmScrollBarsVertical
            m_fltDropCondFrame.ScrollHeight = fullCondH
        Else
            m_fltDropCondFrame.ScrollBars = fmScrollBarsNone
            m_fltDropCondFrame.ScrollHeight = 0!
        End If
        m_fltDropCondFrame.ScrollTop = 0!
        '
        Dim cInW As Single: cInW = MaxSng(54!, m_fltDropCondFrame.InsideWidth)
        Dim cPadX As Single: cPadX = SnapX(6!)
        Dim cCtrlW As Single: cCtrlW = MaxSng(36!, SnapX(cInW - cPadX * 2!))
        Dim opBoxH As Single: opBoxH = SnapY(17.25!)
        Dim valBoxH As Single: valBoxH = SnapY(18!)
        '
        m_fltCondTitleLbl.Move cPadX, SnapY(5.25!), cCtrlW, 18!
        '
        Dim op1Top As Single: op1Top = SnapY(19.5!)
        LayoutDropdownComboVisual m_fltOp1Bg, m_fltOp1Txt, m_fltOp1Arr, cPadX, op1Top, cCtrlW, opBoxH
        m_fltVal1Box.Move cPadX, SnapY(39!), cCtrlW, valBoxH
        m_fltVal1Box.BorderColor = m_selectionColor
        '
        Dim joinTop As Single: joinTop = SnapY(60.75!)
        Dim joinH As Single: joinH = SnapY(15.75!)
        Dim joinW As Single: joinW = SnapX(36!)
        m_fltAndBg.Move cPadX, joinTop, joinW, joinH
        m_fltAndTxt.Move cPadX, SnapY(joinTop + 1.5!), joinW, 12!
        m_fltAndTxt.ZOrder 0
        '
        Dim orLeft As Single: orLeft = SnapX(cPadX + joinW + 4.5!)
        m_fltOrBg.Move orLeft, joinTop, joinW, joinH
        m_fltOrTxt.Move orLeft, SnapY(joinTop + 1.5!), joinW, 12!
        m_fltOrTxt.ZOrder 0
        '
        Dim op2Top As Single: op2Top = SnapY(80.25!)
        LayoutDropdownComboVisual m_fltOp2Bg, m_fltOp2Txt, m_fltOp2Arr, cPadX, op2Top, cCtrlW, opBoxH
        m_fltVal2Box.Move cPadX, SnapY(99.75!), cCtrlW, valBoxH
        m_fltVal2Box.BorderColor = RGB(203, 213, 225)
        '
        m_fltDropCondOverlay.Move 0!, 0!, cInW, MaxSng(fullCondH, m_fltDropCondFrame.InsideHeight)
        PaintFilterCondPanel
    End If
    '
    ' 3. Layout Bottom Action Bar Frame
    Dim botTop As Single: botTop = SnapY(midTop + midH - m_linePtY)
    m_fltDropBotFrame.Move dropLeft, botTop, dropW, botH
    Dim botInW As Single: botInW = MaxSng(60!, m_fltDropBotFrame.InsideWidth)
    Dim botInH As Single: botInH = MaxSng(16!, m_fltDropBotFrame.InsideHeight)
    Dim bPillH As Single: bPillH = SnapY(16.5!)
    Dim bPillTop As Single: bPillTop = SnapY((botInH - bPillH) / 2!)
    Dim bTxtTop As Single: bTxtTop = SnapY(bPillTop + 2.25!)
    '
    If botInW < 124! Then
        Dim btnGap As Single: btnGap = SnapX(3!)
        Dim eachW As Single: eachW = MaxSng(SnapX(18!), SnapX((botInW - 6! - btnGap * 2!) / 3!))
        m_fltDropBtnLeft(0) = SnapX(3!): m_fltDropBtnW(0) = eachW
        m_fltDropBtnW(2) = eachW:        m_fltDropBtnLeft(2) = SnapX(botInW - 3! - eachW)
        m_fltDropBtnW(1) = eachW:        m_fltDropBtnLeft(1) = SnapX(m_fltDropBtnLeft(2) - btnGap - eachW)
    Else
        m_fltDropBtnLeft(0) = SnapX(4.5!): m_fltDropBtnW(0) = SnapX(36!)
        m_fltDropBtnW(2) = SnapX(33.75!):  m_fltDropBtnLeft(2) = SnapX(botInW - 4.5! - m_fltDropBtnW(2))
        m_fltDropBtnW(1) = SnapX(40.5!):   m_fltDropBtnLeft(1) = SnapX(m_fltDropBtnLeft(2) - 3.75! - m_fltDropBtnW(1))
    End If
    '
    Dim b As Long
    For b = 0 To 2
        m_fltDropBtnBg(b).Move m_fltDropBtnLeft(b), bPillTop, m_fltDropBtnW(b), bPillH
        m_fltDropBtnTxt(b).Move m_fltDropBtnLeft(b), bTxtTop, m_fltDropBtnW(b), 12!
        m_fltDropBtnTxt(b).ZOrder 0
    Next b
    m_fltDropBotOverlay.Move 0!, 0!, botInW, botInH
    PaintFilterDropButtons
    '
    ' Show & elevate active sibling frames
    m_fltDropTopFrame.Visible = True
    If m_fltActiveTab = 0 Then
        m_fltDropListFrame.Visible = True
    Else
        m_fltDropCondFrame.Visible = True
    End If
    m_fltDropBotFrame.Visible = True
    '
    m_fltDropTopFrame.ZOrder 0
    If m_fltActiveTab = 0 Then
        m_fltDropListFrame.ZOrder 0
    Else
        m_fltDropCondFrame.ZOrder 0
    End If
    m_fltDropBotFrame.ZOrder 0
    '
    If setInitialFocus Then
        On Error Resume Next
        m_hostFrame.SetFocus
        If m_fltActiveTab = 0 Then
            m_fltDropTopFrame.SetFocus
            m_fltDropSearch.SetFocus
        Else
            m_fltDropCondFrame.SetFocus
            m_fltVal1Box.SelStart = 0
            m_fltVal1Box.SelLength = Len(m_fltVal1Box.Value)
            m_fltVal1Box.SetFocus
        End If
        On Error GoTo 0
    End If
End Sub

Private Sub LayoutDropdownComboVisual(ByVal bgLbl As MSForms.Label _
                                    , ByVal txtLbl As MSForms.Label _
                                    , ByVal arrLbl As MSForms.Label _
                                    , ByVal leftPt As Single _
                                    , ByVal topPt As Single _
                                    , ByVal widthPt As Single _
                                    , ByVal heightPt As Single)
    bgLbl.Move leftPt, topPt, widthPt, heightPt
    txtLbl.Move SnapX(leftPt + 4.5!), SnapY(topPt + 2.25!), MaxSng(16!, SnapX(widthPt - 18!)), 18!
    txtLbl.ZOrder 0
    arrLbl.Move SnapX(leftPt + widthPt - 13.5!), SnapY(topPt + 4.5!), SnapX(11.25!), 18!
    arrLbl.ZOrder 0
End Sub

Private Sub SwitchFilterDropTab(ByVal newTab As Long)
    If Not m_fltShowTabs Then Exit Sub
    If newTab < 0 Or newTab > 1 Or newTab = m_fltActiveTab Then Exit Sub
    If newTab = 1 And Not m_fltDropCondBuilt Then
        EnsureFilterCondChrome
        SyncFilterDropdownThemeColors
        m_suppressFltSearch = True
        m_fltVal1Box.Value = vbNullString
        m_fltVal2Box.Value = vbNullString
        m_suppressFltSearch = False
        If m_fltDropCol >= 0 And m_fltDropCol < m_colCount Then
            Dim colHdr As String: colHdr = Trim$(m_cols(m_fltDropCol).Header)
            If LenB(colHdr) = 0 Then colHdr = "Col " & CStr(m_fltDropCol + 1)
            m_fltCondTitleLbl.Caption = "Show rows where " & colHdr & ":"
        End If
    End If
    m_fltActiveTab = newTab
    m_fltHoverTab = -1
    m_fltDropHoverVis = -1
    m_fltHoverCondHit = -1
    LayoutFilterDropdownFrames True
End Sub

Private Sub PaintFilterDropTabs()
    If Not m_fltShowTabs Or m_fltDropTopFrame Is Nothing Then Exit Sub
    Dim t As Long, isAct As Boolean, isHov As Boolean
    For t = 0 To 1
        isAct = (m_fltActiveTab = t)
        isHov = (m_fltHoverTab = t)
        If isAct Then
            m_fltTabBg(t).BackColor = RGB(219, 234, 254)
            m_fltTabBg(t).BorderColor = m_selectionColor
            m_fltTabTxt(t).ForeColor = RGB(29, 78, 216)
            SetFontBoldSafe m_fltTabTxt(t).Font, True
        ElseIf isHov Then
            m_fltTabBg(t).BackColor = RGB(241, 245, 249)
            m_fltTabBg(t).BorderColor = RGB(148, 163, 184)
            m_fltTabTxt(t).ForeColor = m_foreColor
            SetFontBoldSafe m_fltTabTxt(t).Font, False
        Else
            m_fltTabBg(t).BackColor = RGB(248, 250, 252)
            m_fltTabBg(t).BorderColor = RGB(203, 213, 225)
            m_fltTabTxt(t).ForeColor = m_headerForeColor
            SetFontBoldSafe m_fltTabTxt(t).Font, False
        End If
    Next t
End Sub

Private Sub PaintFilterCondPanel()
    If Not m_fltDropCondBuilt Or m_fltDropCondFrame Is Nothing Then Exit Sub
    '
    Dim op1Active As Boolean: op1Active = (m_fltOpMenuTarget = 1)
    Dim op1Hov As Boolean: op1Hov = (m_fltHoverCondHit = 1)
    m_fltOp1Txt.Caption = GetCondOpDisplayLabel(m_fltDataKind, m_fltDraftOp1)
    m_fltOp1Txt.ForeColor = m_foreColor
    m_fltOp1Bg.BackColor = IIf(op1Active Or op1Hov, RGB(241, 245, 249), RGB(248, 250, 252))
    m_fltOp1Bg.BorderColor = IIf(op1Active, m_selectionColor, IIf(op1Hov, RGB(148, 163, 184), RGB(203, 213, 225)))
    '
    Dim op2Active As Boolean: op2Active = (m_fltOpMenuTarget = 2)
    Dim op2Hov As Boolean: op2Hov = (m_fltHoverCondHit = 4)
    m_fltOp2Txt.Caption = GetCondOpDisplayLabel(m_fltDataKind, m_fltDraftOp2)
    m_fltOp2Txt.ForeColor = IIf(m_fltDraftOp2 = copNone, m_footerForeColor, m_foreColor)
    m_fltOp2Bg.BackColor = IIf(op2Active Or op2Hov, RGB(241, 245, 249), RGB(248, 250, 252))
    m_fltOp2Bg.BorderColor = IIf(op2Active, m_selectionColor, IIf(op2Hov, RGB(148, 163, 184), RGB(203, 213, 225)))
    '
    ' And / Or segmented pills
    Dim andSel As Boolean: andSel = (Not m_fltDraftJoinOr)
    Dim andHov As Boolean: andHov = (m_fltHoverCondHit = 2)
    m_fltAndBg.BackColor = IIf(andSel, RGB(219, 234, 254), IIf(andHov, RGB(241, 245, 249), RGB(255, 255, 255)))
    m_fltAndBg.BorderColor = IIf(andSel, m_selectionColor, IIf(andHov, RGB(148, 163, 184), RGB(203, 213, 225)))
    m_fltAndTxt.ForeColor = IIf(andSel, RGB(29, 78, 216), m_headerForeColor)
    SetFontBoldSafe m_fltAndTxt.Font, andSel
    '
    Dim orSel As Boolean: orSel = m_fltDraftJoinOr
    Dim orHov As Boolean: orHov = (m_fltHoverCondHit = 3)
    m_fltOrBg.BackColor = IIf(orSel, RGB(219, 234, 254), IIf(orHov, RGB(241, 245, 249), RGB(255, 255, 255)))
    m_fltOrBg.BorderColor = IIf(orSel, m_selectionColor, IIf(orHov, RGB(148, 163, 184), RGB(203, 213, 225)))
    m_fltOrTxt.ForeColor = IIf(orSel, RGB(29, 78, 216), m_headerForeColor)
    SetFontBoldSafe m_fltOrTxt.Font, orSel
    '
    ' Keep Value TextBoxes clickable directly above the condition overlay!
    m_fltDropCondOverlay.ZOrder 0
    m_fltVal1Box.ZOrder 0
    m_fltVal2Box.ZOrder 0
End Sub

Private Sub OpenFilterOpMenu(ByVal targetSlot As Long)
    If Not m_fltDropOpen Or m_fltActiveTab <> 1 Then Exit Sub
    If m_fltOpMenuTarget = targetSlot Then
        CloseFilterOpMenu
        Exit Sub
    End If
    '
    m_fltOpMenuTarget = targetSlot
    m_fltOpHoverIdx = -1
    m_fltOpItemCount = 0
    '
    If targetSlot = 2 Then
        AddOpMenuItem copNone
    End If
    '
    Select Case m_fltDataKind
        Case cfkNumber, cfkDate
            AddOpMenuItem copEquals
            AddOpMenuItem copNotEquals
            AddOpMenuItem copGreater
            AddOpMenuItem copGreaterEq
            AddOpMenuItem copLess
            AddOpMenuItem copLessEq
            If targetSlot = 1 Then AddOpMenuItem copBetweenPreset
        '
        Case Else
            AddOpMenuItem copContains
            AddOpMenuItem copNotContains
            AddOpMenuItem copEquals
            AddOpMenuItem copNotEquals
            AddOpMenuItem copBeginsWith
            AddOpMenuItem copNotBeginsWith
            AddOpMenuItem copEndsWith
            AddOpMenuItem copNotEndsWith
    End Select
    '
    Dim targetBg As MSForms.Label
    Set targetBg = IIf(targetSlot = 1, m_fltOp1Bg, m_fltOp2Bg)
    '
    Dim itemH As Single: itemH = SnapY(15.75!)
    Dim menuW As Single: menuW = targetBg.Width
    Dim contentH As Single: contentH = SnapY(CSng(m_fltOpItemCount) * itemH)
    Dim rawMenuH As Single: rawMenuH = SnapY(contentH + 2.25!)
    Dim menuLeft As Single: menuLeft = SnapX(m_fltDropCondFrame.Left + targetBg.Left)
    Dim boxHostTop As Single: boxHostTop = SnapY(m_fltDropCondFrame.Top + targetBg.Top - m_fltDropCondFrame.ScrollTop)
    Dim hostInH As Single: hostInH = m_hostFrame.InsideHeight
    Dim maxMenuFit As Single: maxMenuFit = MaxSng(SnapY(34!), hostInH - 4.5!)
    Dim menuH As Single: menuH = SnapY(MinSng(rawMenuH, maxMenuFit))
    '
    Dim menuTop As Single
    If boxHostTop + targetBg.Height + menuH <= hostInH - 1.5! Then
        menuTop = SnapY(boxHostTop + targetBg.Height - m_linePtY)
    ElseIf boxHostTop - menuH >= 1.5! Then
        menuTop = SnapY(boxHostTop - menuH + m_linePtY)
    Else
        menuTop = SnapY(ClampSng(boxHostTop + targetBg.Height - m_linePtY, 1.5!, MaxSng(1.5!, hostInH - menuH - 1.5!)))
    End If
    '
    m_fltOpMenuFrame.Move menuLeft, menuTop, menuW, menuH
    If contentH > m_fltOpMenuFrame.InsideHeight + 0.5! Then
        m_fltOpMenuFrame.ScrollBars = fmScrollBarsVertical
        m_fltOpMenuFrame.ScrollHeight = contentH
    Else
        m_fltOpMenuFrame.ScrollBars = fmScrollBarsNone
        m_fltOpMenuFrame.ScrollHeight = 0!
    End If
    m_fltOpMenuFrame.ScrollTop = 0!
    Dim mInW As Single: mInW = MaxSng(30!, m_fltOpMenuFrame.InsideWidth)
    Dim mInH As Single: mInH = MaxSng(12!, m_fltOpMenuFrame.InsideHeight)
    '
    Dim i As Long
    For i = 0 To FLT_OP_MAX_ITEMS - 1
        If i < m_fltOpItemCount Then
            Dim iy As Single: iy = SnapY(CSng(i) * itemH)
            m_fltOpItemTxt(i).Move SnapX(5.25!), SnapY(iy + 1.5!), MaxSng(12!, mInW - 9!), 18!
            m_fltOpItemTxt(i).Caption = GetCondOpDisplayLabel(m_fltDataKind, m_fltOpItemCode(i))
            m_fltOpItemTxt(i).Visible = True
        Else
            m_fltOpItemTxt(i).Visible = False
        End If
    Next i
    '
    m_fltOpMenuOverlay.Move 0!, 0!, mInW, MaxSng(mInH, m_fltOpMenuFrame.ScrollHeight)
    PaintFilterOpMenu
    PaintFilterCondPanel
    '
    m_fltOpMenuFrame.Visible = True
    m_fltOpMenuFrame.ZOrder 0
End Sub

Private Sub AddOpMenuItem(ByVal op As CondOpCode)
    If m_fltOpItemCount >= FLT_OP_MAX_ITEMS Then Exit Sub
    m_fltOpItemCode(m_fltOpItemCount) = op
    m_fltOpItemCount = m_fltOpItemCount + 1
End Sub

Private Sub UpdateFilterOpHoverBand()
    If Not m_fltDropCondBuilt Or m_fltOpHoverBand Is Nothing Then Exit Sub
    If m_fltOpMenuTarget = 0 Or m_fltOpHoverIdx < 0 Or m_fltOpHoverIdx >= m_fltOpItemCount Then
        If m_fltOpHoverBand.Visible Then m_fltOpHoverBand.Visible = False
        Exit Sub
    End If
    Dim itemH As Single: itemH = SnapY(15.75!)
    Dim mInW As Single: mInW = MaxSng(30!, m_fltOpMenuFrame.InsideWidth)
    If m_fltOpHoverBand.BackColor <> m_hoverColor Then m_fltOpHoverBand.BackColor = m_hoverColor
    MoveControlIfNeeded m_fltOpHoverBand, 0!, SnapY(CSng(m_fltOpHoverIdx) * itemH), mInW, itemH
    If Not m_fltOpHoverBand.Visible Then m_fltOpHoverBand.Visible = True
End Sub

Private Sub PaintFilterOpMenu()
    If Not m_fltDropCondBuilt Or m_fltOpMenuFrame Is Nothing Or m_fltOpMenuTarget = 0 Then Exit Sub
    Dim curCode As CondOpCode
    curCode = IIf(m_fltOpMenuTarget = 1, m_fltDraftOp1, m_fltDraftOp2)
    Dim itemH As Single: itemH = SnapY(15.75!)
    Dim mInW As Single: mInW = MaxSng(30!, m_fltOpMenuFrame.InsideWidth)
    '
    Dim i As Long, isSel As Boolean, selIdx As Long: selIdx = -1
    Dim wantFg As Long
    For i = 0 To m_fltOpItemCount - 1
        isSel = (m_fltOpItemCode(i) = curCode)
        If isSel Then selIdx = i
        wantFg = IIf(isSel, RGB(29, 78, 216), m_foreColor)
        If m_fltOpItemTxt(i).ForeColor <> wantFg Then m_fltOpItemTxt(i).ForeColor = wantFg
        SetFontBoldSafe m_fltOpItemTxt(i).Font, isSel
    Next i
    '
    If selIdx >= 0 Then
        MoveControlIfNeeded m_fltOpSelBand, 0!, SnapY(CSng(selIdx) * itemH), mInW, itemH
        If Not m_fltOpSelBand.Visible Then m_fltOpSelBand.Visible = True
    ElseIf m_fltOpSelBand.Visible Then
        m_fltOpSelBand.Visible = False
    End If
    UpdateFilterOpHoverBand
End Sub

Private Sub CloseFilterOpMenu()
    If m_fltOpMenuTarget = 0 Then
        If Not m_fltOpMenuFrame Is Nothing Then
            If m_fltOpMenuFrame.Visible Then m_fltOpMenuFrame.Visible = False
        End If
        Exit Sub
    End If
    m_fltOpMenuTarget = 0
    m_fltOpHoverIdx = -1
    If Not m_fltOpMenuFrame Is Nothing Then m_fltOpMenuFrame.Visible = False
    If m_fltDropOpen And m_fltActiveTab = 1 Then PaintFilterCondPanel
End Sub

Private Sub CloseFilterDropdown()
    If Not m_fltDropOpen Then Exit Sub
    Dim wasFilterMode As Boolean: wasFilterMode = (m_fltDropMode = dpmFilter)
    CloseFilterOpMenu
    m_fltDropOpen = False
    m_fltDropMode = dpmFilter
    m_fltDropCol = -1
    m_pickSelVisIdx = -1
    m_pickUserNavigated = False
    m_fltDropHoverVis = -1
    m_fltDropHoverBtn = -1
    m_fltHoverTab = -1
    m_fltHoverCondHit = -1
    If Not m_fltDropTopFrame Is Nothing Then m_fltDropTopFrame.Visible = False
    If Not m_fltDropListFrame Is Nothing Then m_fltDropListFrame.Visible = False
    If Not m_fltDropCondFrame Is Nothing Then m_fltDropCondFrame.Visible = False
    If Not m_fltDropBotFrame Is Nothing Then m_fltDropBotFrame.Visible = False
    If wasFilterMode Then RefreshHeadersAndFilters
End Sub

' Fast O(N) pure-VBA hash-deduplicated distinct values collector + pre-keyed natural MergeSort
Private Sub CollectDistinctColumnItems(ByVal Col As Long)
    m_fltDropTotalItems = 0
    Erase m_fltDropKeys
    Erase m_fltDropLabels
    Erase m_fltDropChecked
    If m_totalRows <= 0 Then Exit Sub
    '
    Dim otherFlts() As CompiledColFilter
    Dim otherCnt As Long: otherCnt = CompileColumnFilters(otherFlts, Col)
    Dim gLower As String: gLower = LCase$(Trim$(m_globalFilter))
    Dim hasGlobal As Boolean: hasGlobal = (LenB(gLower) > 0)
    If hasGlobal Then EnsureSearchCacheCapacity
    EnsureDisplayCache
    '
    Dim hashBuckets As Long: hashBuckets = 4096
    Do While hashBuckets < m_totalRows And hashBuckets < 65536
        hashBuckets = hashBuckets * 2
    Loop
    Dim hashMask As Long: hashMask = hashBuckets - 1
    Dim heads() As Long: ReDim heads(0 To hashBuckets - 1)
    Dim b As Long
    For b = 0 To hashBuckets - 1
        heads(b) = -1
    Next b
    '
    Dim cap As Long: cap = MinLng(m_totalRows, 256)
    If cap < 16 Then cap = 16
    Dim keys() As String: ReDim keys(0 To cap - 1)
    Dim lbls() As String: ReDim lbls(0 To cap - 1)
    Dim repKind() As Byte: ReDim repKind(0 To cap - 1)
    Dim repNum() As Double: ReDim repNum(0 To cap - 1)
    Dim nextIdx() As Long: ReDim nextIdx(0 To cap - 1)
    Dim itemCnt As Long: itemCnt = 0
    Dim hasBlank As Boolean: hasBlank = False
    Dim isBadgeCol As Boolean: isBadgeCol = (m_cols(Col).ColType = lbColColorBadge)
    '
    Dim r As Long, rawVal As Variant, dispStr As String, kLow As String, dummySortStr As String
    Dim h As Long, probe As Long, found As Boolean
    '
    For r = 0 To m_totalRows - 1
        If otherCnt > 0 Then
            If Not RowMatchesCompiledFilters(r, otherFlts, otherCnt) Then GoTo NextRowDistinct
        End If
        If hasGlobal Then
            If InStr(1, GetRowSearchBlob(r), gLower, vbBinaryCompare) = 0 Then GoTo NextRowDistinct
        End If
        '
        dispStr = GetCachedCellDisplay(r, Col)
        If LenB(dispStr) = 0 Then
            hasBlank = True
        Else
            kLow = LCase$(dispStr)
            h = HashFilterKey(kLow) And hashMask
            probe = heads(h)
            found = False
            Do While probe >= 0
                If StrComp(keys(probe), kLow, vbBinaryCompare) = 0 Then
                    found = True
                    Exit Do
                End If
                probe = nextIdx(probe)
            Loop
            '
            If Not found Then
                If itemCnt >= cap Then
                    cap = cap * 2
                    ReDim Preserve keys(0 To cap - 1)
                    ReDim Preserve lbls(0 To cap - 1)
                    ReDim Preserve repKind(0 To cap - 1)
                    ReDim Preserve repNum(0 To cap - 1)
                    ReDim Preserve nextIdx(0 To cap - 1)
                End If
                keys(itemCnt) = kLow
                lbls(itemCnt) = dispStr
                If isBadgeCol Then
                    rawVal = dispStr
                Else
                    rawVal = m_data(Col, r)
                End If
                ClassifyVariantSortKey rawVal, False, repKind(itemCnt), repNum(itemCnt), dummySortStr
                nextIdx(itemCnt) = heads(h)
                heads(h) = itemCnt
                itemCnt = itemCnt + 1
            End If
        End If
NextRowDistinct:
    Next r
    '
    Dim totalCnt As Long: totalCnt = itemCnt + IIf(hasBlank, 1, 0)
    If totalCnt = 0 Then Exit Sub
    '
    Dim order() As Long: ReDim order(0 To itemCnt)
    Dim aux() As Long: ReDim aux(0 To itemCnt)
    Dim i As Long
    For i = 0 To itemCnt - 1
        order(i) = i
    Next i
    If itemCnt > 1 Then
        SortDistinctOrder 0, itemCnt - 1, order, aux, repKind, repNum, keys, lbls
    End If
    '
    ReDim m_fltDropKeys(0 To totalCnt - 1)
    ReDim m_fltDropLabels(0 To totalCnt - 1)
    ReDim m_fltDropChecked(0 To totalCnt - 1)
    '
    For i = 0 To itemCnt - 1
        m_fltDropKeys(i) = keys(order(i))
        m_fltDropLabels(i) = lbls(order(i))
    Next i
    If hasBlank Then
        m_fltDropKeys(totalCnt - 1) = vbNullString
        m_fltDropLabels(totalCnt - 1) = "(Blanks)"
    End If
    '
    m_fltDropTotalItems = totalCnt
    For i = 0 To totalCnt - 1
        If m_cols(Col).HasValueSet Then
            m_fltDropChecked(i) = InSortedStringSet(m_fltDropKeys(i), m_cols(Col).AllowedValues, m_cols(Col).AllowedSetCount)
        Else
            m_fltDropChecked(i) = True
        End If
    Next i
End Sub

Private Function HashFilterKey(ByRef s As String) As Long
    Dim n As Long: n = Len(s)
    Dim h As Long: h = (n And &H3FFFFF) * 397&
    If n <= 12 Then
        Dim i As Long
        For i = 1 To n
            h = ((h And &H1FFFFFF) * 31&) Xor (AscW(Mid$(s, i, 1)) And &HFFFF&)
        Next i
    Else
        h = ((h And &H1FFFFFF) * 31&) Xor (AscW(Left$(s, 1)) And &HFFFF&)
        h = ((h And &H1FFFFFF) * 31&) Xor (AscW(Mid$(s, 2, 1)) And &HFFFF&)
        Dim stepSz As Long: stepSz = (n - 3) \ 7
        If stepSz < 1 Then stepSz = 1
        Dim pos As Long: pos = 3
        Dim k As Long
        For k = 1 To 6
            pos = pos + stepSz
            If pos >= n Then pos = n - 1
            h = ((h And &H1FFFFFF) * 31&) Xor (AscW(Mid$(s, pos, 1)) And &HFFFF&)
        Next k
        h = ((h And &H1FFFFFF) * 31&) Xor (AscW(Mid$(s, n - 1, 1)) And &HFFFF&)
        h = ((h And &H1FFFFFF) * 31&) Xor (AscW(Right$(s, 1)) And &HFFFF&)
    End If
    h = h Xor (h \ 32768&)
    HashFilterKey = h And &H7FFFFFFF
End Function

Private Sub SortDistinctOrder(ByVal lo As Long _
                            , ByVal hi As Long _
                            , ByRef order() As Long _
                            , ByRef aux() As Long _
                            , ByRef repKind() As Byte _
                            , ByRef repNum() As Double _
                            , ByRef keys() As String _
                            , ByRef lbls() As String)
    If lo >= hi Then Exit Sub
    Dim midIdx As Long: midIdx = lo + (hi - lo) \ 2
    SortDistinctOrder lo, midIdx, order, aux, repKind, repNum, keys, lbls
    SortDistinctOrder midIdx + 1, hi, order, aux, repKind, repNum, keys, lbls
    '
    Dim k As Long
    For k = lo To hi
        aux(k) = order(k)
    Next k
    '
    Dim i As Long: i = lo
    Dim j As Long: j = midIdx + 1
    Dim a As Long, b As Long, cmp As Long
    k = lo
    Do While i <= midIdx And j <= hi
        a = aux(i): b = aux(j)
        If repKind(a) <> repKind(b) Then
            cmp = CLng(repKind(a)) - CLng(repKind(b))
        ElseIf repKind(a) = 0 Or repKind(a) = 2 Then
            If repNum(a) < repNum(b) Then
                cmp = -1
            ElseIf repNum(a) > repNum(b) Then
                cmp = 1
            Else
                cmp = StrComp(keys(a), keys(b), vbBinaryCompare)
            End If
        Else
            cmp = StrComp(keys(a), keys(b), vbBinaryCompare)
            If cmp = 0 Then cmp = StrComp(lbls(a), lbls(b), vbBinaryCompare)
        End If
        If cmp <= 0 Then
            order(k) = a: i = i + 1
        Else
            order(k) = b: j = j + 1
        End If
        k = k + 1
    Loop
    Do While i <= midIdx
        order(k) = aux(i): i = i + 1: k = k + 1
    Loop
    Do While j <= hi
        order(k) = aux(j): j = j + 1: k = k + 1
    Loop
End Sub

Private Sub SortStringsBinary(ByRef arr() As String, ByVal lo As Long, ByVal hi As Long, ByRef aux() As String)
    If lo >= hi Then Exit Sub
    Dim midIdx As Long: midIdx = lo + (hi - lo) \ 2
    SortStringsBinary arr, lo, midIdx, aux
    SortStringsBinary arr, midIdx + 1, hi, aux
    '
    Dim k As Long
    For k = lo To hi
        aux(k) = arr(k)
    Next k
    '
    Dim i As Long: i = lo
    Dim j As Long: j = midIdx + 1
    k = lo
    Do While i <= midIdx And j <= hi
        If StrComp(aux(i), aux(j), vbBinaryCompare) <= 0 Then
            arr(k) = aux(i): i = i + 1
        Else
            arr(k) = aux(j): j = j + 1
        End If
        k = k + 1
    Loop
    Do While i <= midIdx
        arr(k) = aux(i): i = i + 1: k = k + 1
    Loop
    Do While j <= hi
        arr(k) = aux(j): j = j + 1: k = k + 1
    Loop
End Sub

Private Sub RebuildFilterDropView()
    InvalidateFilterDropPool
    m_fltDropVisCount = 0
    If m_fltDropTotalItems <= 0 Then Exit Sub
    '
    ReDim m_fltDropVisMap(0 To m_fltDropTotalItems - 1)
    Dim q As String: q = LCase$(Trim$(m_fltDropSearch.Value))
    Dim hasQ As Boolean: hasQ = (LenB(q) > 0)
    Dim i As Long
    '
    For i = 0 To m_fltDropTotalItems - 1
        If Not hasQ Then
            m_fltDropVisMap(m_fltDropVisCount) = i
            m_fltDropVisCount = m_fltDropVisCount + 1
        ElseIf LenB(m_fltDropKeys(i)) > 0 Then
            If InStr(1, m_fltDropKeys(i), q, vbBinaryCompare) > 0 Then
                m_fltDropVisMap(m_fltDropVisCount) = i
                m_fltDropVisCount = m_fltDropVisCount + 1
            End If
        ElseIf InStr(1, "(blanks)", q, vbBinaryCompare) > 0 Then
            m_fltDropVisMap(m_fltDropVisCount) = i
            m_fltDropVisCount = m_fltDropVisCount + 1
        End If
    Next i
End Sub

Private Sub UpdateFilterDropScrollBar()
    If m_fltDropListFrame Is Nothing Then Exit Sub
    Dim totalH As Single: totalH = CSng(m_fltDropVisCount) * m_fltDropItemH
    Dim inH As Single: inH = m_fltDropListFrame.InsideHeight
    If totalH > inH + 0.5! Then
        m_fltDropListFrame.ScrollBars = fmScrollBarsVertical
        m_fltDropListFrame.ScrollHeight = MinSng(MAX_SAFE_SCROLL_PT, totalH)
    Else
        m_fltDropListFrame.ScrollBars = fmScrollBarsNone
        m_fltDropListFrame.ScrollHeight = 0!
        m_fltDropScrollCarry = 0!
        m_inFltDropScrollSync = True
        m_fltDropListFrame.ScrollTop = 0!
        m_inFltDropScrollSync = False
    End If
    Dim inW As Single: inW = MaxSng(30!, m_fltDropListFrame.InsideWidth)
    MoveControlIfNeeded m_fltDropListOverlay, 0!, 0!, inW, MaxSng(MaxSng(16!, m_fltDropListFrame.InsideHeight), m_fltDropListFrame.ScrollHeight)
End Sub

Private Sub UpdateSelectAllVisual()
    If m_fltDropAllBox Is Nothing Or m_fltActiveTab <> 0 Then Exit Sub
    Dim visCnt As Long: visCnt = m_fltDropVisCount
    Dim chkCnt As Long, v As Long
    For v = 0 To visCnt - 1
        If m_fltDropChecked(m_fltDropVisMap(v)) Then chkCnt = chkCnt + 1
    Next v
    '
    m_fltDropAllBg.BackColor = IIf(m_fltDropHoverVis = -2, m_hoverColor, RGB(255, 255, 255))
    '
    If visCnt > 0 And chkCnt = visCnt Then
        m_fltDropAllBox.BackColor = m_selectionColor
        m_fltDropAllBox.BorderColor = m_selectionColor
        m_fltDropAllDot.Visible = False
        m_fltDropAllChk.Visible = True
        m_fltDropAllChk.ZOrder 0
    ElseIf chkCnt > 0 Then
        m_fltDropAllBox.BackColor = RGB(255, 255, 255)
        m_fltDropAllBox.BorderColor = m_selectionColor
        m_fltDropAllChk.Visible = False
        m_fltDropAllDot.Visible = True
        m_fltDropAllDot.ZOrder 0
    Else
        m_fltDropAllBox.BackColor = RGB(255, 255, 255)
        m_fltDropAllBox.BorderColor = RGB(148, 163, 184)
        m_fltDropAllChk.Visible = False
        m_fltDropAllDot.Visible = False
    End If
    m_fltDropAllLbl.ZOrder 0
    m_fltDropTopOverlay.ZOrder 0
    If m_fltDropSearch.Visible Then m_fltDropSearch.ZOrder 0
End Sub

' O(1) hover band update for Values checklist (moves 1 shared background label instead of scanning pool!)
Private Sub UpdateFilterDropHoverBand(ByVal targetScrollTop As Single)
    If Not m_fltDropBuilt Or m_fltDropHoverBand Is Nothing Then Exit Sub
    Dim effVis As Long: effVis = m_fltDropHoverVis
    Dim bandBg As Long: bandBg = m_hoverColor
    If m_fltDropMode = dpmPickList And effVis < 0 Then
        effVis = m_pickSelVisIdx
        bandBg = RGB(219, 234, 254)
    End If
    If Not m_fltDropOpen Or m_fltActiveTab <> 0 Or effVis < 0 Or effVis >= m_fltDropVisCount Then
        If m_fltDropHoverBand.Visible Then m_fltDropHoverBand.Visible = False
        Exit Sub
    End If
    Dim inW As Single: inW = MaxSng(30!, m_fltDropListFrame.InsideWidth)
    Dim inH As Single: inH = MaxSng(16!, m_fltDropListFrame.InsideHeight)
    Dim scaled As Boolean: scaled = (CSng(m_fltDropVisCount) * m_fltDropItemH > MAX_SAFE_SCROLL_PT)
    Dim rowY As Single
    If Not scaled Then
        rowY = SnapY(CSng(effVis) * m_fltDropItemH)
    Else
        Dim maxSc As Single: maxSc = MaxSng(1!, m_fltDropListFrame.ScrollHeight - inH)
        Dim maxTopIdx As Long: maxTopIdx = MaxLng(0, m_fltDropVisCount - MaxLng(1, Int(inH / m_fltDropItemH)))
        Dim firstVis As Long: firstVis = CLng(Round((targetScrollTop / maxSc) * CDbl(maxTopIdx), 0))
        rowY = SnapY(SnapY(targetScrollTop) + CSng(effVis - firstVis) * m_fltDropItemH)
    End If
    If m_fltDropHoverBand.BackColor <> bandBg Then m_fltDropHoverBand.BackColor = bandBg
    MoveControlIfNeeded m_fltDropHoverBand, 0!, rowY, inW, m_fltDropItemH
    If Not m_fltDropHoverBand.Visible Then m_fltDropHoverBand.Visible = True
End Sub

' Renders virtualized checklist slots using the exact same non-bold checkbox geometry as lbColCheckBox!
Private Sub RenderFilterDropList(ByVal targetScrollTop As Single)
    If m_fltDropListFrame Is Nothing Or m_fltActiveTab <> 0 Then Exit Sub
    Dim inW As Single: inW = MaxSng(30!, m_fltDropListFrame.InsideWidth)
    Dim inH As Single: inH = MaxSng(16!, m_fltDropListFrame.InsideHeight)
    '
    Dim s As Long
    If m_fltDropVisCount = 0 Then
        For s = 0 To FLT_DROP_POOL_SIZE - 1
            HideFilterDropSlot s
        Next s
        If m_fltDropHoverBand.Visible Then m_fltDropHoverBand.Visible = False
        m_fltDropEmptyLbl.Move 0!, SnapY(targetScrollTop + MaxSng(4!, (inH - 12!) / 2!)), inW, 18!
        m_fltDropEmptyLbl.Visible = True
        m_fltDropListOverlay.ZOrder 0
        Exit Sub
    End If
    m_fltDropEmptyLbl.Visible = False
    '
    Dim scaled As Boolean: scaled = (CSng(m_fltDropVisCount) * m_fltDropItemH > MAX_SAFE_SCROLL_PT)
    Dim firstVis As Long
    If Not scaled Then
        firstVis = Int(targetScrollTop / m_fltDropItemH)
    Else
        Dim maxSc As Single: maxSc = MaxSng(1!, m_fltDropListFrame.ScrollHeight - inH)
        Dim maxTopIdx As Long: maxTopIdx = MaxLng(0, m_fltDropVisCount - MaxLng(1, Int(inH / m_fltDropItemH)))
        firstVis = CLng(Round((targetScrollTop / maxSc) * CDbl(maxTopIdx), 0))
    End If
    If firstVis < 0 Then firstVis = 0
    '
    Dim visSlots As Long: visSlots = MinLng(FLT_DROP_POOL_SIZE, Int(inH / m_fltDropItemH) + 2)
    Dim lastVis As Long: lastVis = MinLng(m_fltDropVisCount - 1, firstVis + visSlots - 1)
    '
    Dim used(0 To FLT_DROP_POOL_SIZE - 1) As Boolean
    Dim v As Long, slotIdx As Long, rowY As Single, itemIdx As Long, isChk As Boolean
    Dim boxSz As Single: boxSz = SnapX(ClampSng(m_measuredTextHeight - 1.5!, 9!, 12!))
    Dim chkH As Single: chkH = MaxSng(36!, m_cellLabelHeightPt)
    Dim boxOffY As Single: boxOffY = SnapY((m_fltDropItemH - boxSz) / 2!)
    Dim txtOffY As Single: txtOffY = SnapY(2.25!)
    Dim baseDropTop As Single: baseDropTop = SnapY(targetScrollTop)
    Dim isPickMode As Boolean: isPickMode = (m_fltDropMode = dpmPickList)
    Dim txtLeft As Single: txtLeft = IIf(isPickMode, SnapX(6!), SnapX(6! + boxSz + 4.5!))
    Dim txtW As Single: txtW = MaxSng(12!, inW - txtLeft - 2.25!)
    '
    For v = firstVis To lastVis
        slotIdx = v Mod FLT_DROP_POOL_SIZE
        If Not scaled Then
            rowY = SnapY(CSng(v) * m_fltDropItemH)
        Else
            rowY = SnapY(baseDropTop + CSng(v - firstVis) * m_fltDropItemH)
        End If
        used(slotIdx) = True
        itemIdx = m_fltDropVisMap(v)
        If isPickMode Then
            isChk = (v = m_pickSelVisIdx)
        Else
            isChk = m_fltDropChecked(itemIdx)
        End If
        '
        With m_fltDropPool(slotIdx)
            Dim wasCold As Boolean: wasCold = (.BoundVisIdx = -1)
            If Not isPickMode And .BoundVisIdx = v And .BoundItemIdx = itemIdx And .BoundChecked = isChk And Abs(.TopPt - rowY) < 0.05! Then
                GoTo NextDropSlot
            End If
            .BoundVisIdx = v
            .BoundItemIdx = itemIdx
            .BoundChecked = isChk
            .TopPt = rowY
            '
            If isPickMode Then
                If .ChkBox.Visible Then .ChkBox.Visible = False
                If .ChkMark.Visible Then .ChkMark.Visible = False
                Dim pickFg As Long: pickFg = IIf(isChk, RGB(29, 78, 216), m_foreColor)
                MoveControlIfNeeded .TxtLbl, txtLeft, rowY + txtOffY, txtW, chkH
                If .TxtLbl.Caption <> m_fltDropLabels(itemIdx) Then .TxtLbl.Caption = m_fltDropLabels(itemIdx)
                If .TxtLbl.ForeColor <> pickFg Then .TxtLbl.ForeColor = pickFg
                SetFontBoldSafe .TxtLbl.Font, isChk
                If Not .TxtLbl.Visible Then .TxtLbl.Visible = True
            Else
                Dim bTop As Single: bTop = rowY + boxOffY
                MoveControlIfNeeded .ChkBox, SnapX(6!), bTop, boxSz, boxSz
                If isChk Then
                    If .ChkBox.BackColor <> m_selectionColor Then .ChkBox.BackColor = m_selectionColor
                    If .ChkBox.BorderColor <> m_selectionColor Then .ChkBox.BorderColor = m_selectionColor
                    #If Mac Then
                        MoveControlIfNeeded .ChkMark, SnapX(6! - 3!), bTop, boxSz + 6!, chkH
                    #Else
                        MoveControlIfNeeded .ChkMark, SnapX(6! - 3! + m_pxToPtX), bTop, boxSz + 6!, chkH
                    #End If
                    If Not .ChkMark.Visible Then .ChkMark.Visible = True
                Else
                    If .ChkBox.BackColor <> RGB(255, 255, 255) Then .ChkBox.BackColor = RGB(255, 255, 255)
                    If .ChkBox.BorderColor <> RGB(148, 163, 184) Then .ChkBox.BorderColor = RGB(148, 163, 184)
                    If .ChkMark.Visible Then .ChkMark.Visible = False
                End If
                If Not .ChkBox.Visible Then .ChkBox.Visible = True
                '
                MoveControlIfNeeded .TxtLbl, txtLeft, rowY + txtOffY, txtW, chkH
                If .TxtLbl.Caption <> m_fltDropLabels(itemIdx) Then .TxtLbl.Caption = m_fltDropLabels(itemIdx)
                If wasCold Then
                    If .TxtLbl.ForeColor <> m_foreColor Then .TxtLbl.ForeColor = m_foreColor
                    SetFontBoldSafe .TxtLbl.Font, False
                End If
                If Not .TxtLbl.Visible Then .TxtLbl.Visible = True
            End If
        End With
NextDropSlot:
    Next v
    '
    For s = 0 To FLT_DROP_POOL_SIZE - 1
        If Not used(s) Then HideFilterDropSlot s
    Next s
    UpdateFilterDropHoverBand targetScrollTop
End Sub

Private Sub HideFilterDropSlot(ByVal slotIdx As Long)
    With m_fltDropPool(slotIdx)
        .BoundVisIdx = -1
        If .ChkBox.Visible Then .ChkBox.Visible = False
        If .ChkMark.Visible Then .ChkMark.Visible = False
        If .TxtLbl.Visible Then .TxtLbl.Visible = False
    End With
End Sub

Private Sub InvalidateFilterDropPool()
    Dim s As Long
    For s = 0 To FLT_DROP_POOL_SIZE - 1
        m_fltDropPool(s).BoundVisIdx = -1
    Next s
End Sub

Private Sub PaintFilterDropButtons()
    If m_fltDropBotFrame Is Nothing Then Exit Sub
    Dim b As Long, isHov As Boolean
    For b = 0 To 2
        isHov = (m_fltDropHoverBtn = b)
        If b = 2 Then
            m_fltDropBtnBg(b).BackColor = IIf(isHov, RGB(29, 78, 216), m_selectionColor)
            m_fltDropBtnBg(b).BorderColor = IIf(isHov, RGB(29, 78, 216), m_selectionColor)
            m_fltDropBtnTxt(b).ForeColor = RGB(255, 255, 255)
        Else
            m_fltDropBtnBg(b).BackColor = IIf(isHov, RGB(241, 245, 249), RGB(255, 255, 255))
            m_fltDropBtnBg(b).BorderColor = IIf(isHov, RGB(148, 163, 184), m_gridLineColor)
            m_fltDropBtnTxt(b).ForeColor = IIf(isHov, m_foreColor, m_headerForeColor)
        End If
    Next b
    m_fltDropBotOverlay.ZOrder 0
End Sub

Private Sub ApplyFilterDropdown()
    If Not m_fltDropOpen Or m_fltDropCol < 0 Or m_fltDropCol >= m_colCount Then Exit Sub
    Dim colIdx As Long: colIdx = m_fltDropCol
    Dim activeSrc As Long: activeSrc = ActiveSourceRow()
    '
    If m_fltActiveTab = 1 Then
        Dim v1 As String: v1 = Trim$(m_fltVal1Box.Value)
        Dim v2 As String: v2 = Trim$(m_fltVal2Box.Value)
        Dim has1 As Boolean: has1 = (LenB(v1) > 0 And m_fltDraftOp1 <> copNone)
        Dim has2 As Boolean: has2 = (LenB(v2) > 0 And m_fltDraftOp2 <> copNone)
        '
        If Not has1 And Not has2 Then
            ClearSingleColumnFilter colIdx
            Exit Sub
        End If
        '
        Dim testCl1 As CompiledClause, testCl2 As CompiledClause
        If has1 Then
            If Not CompileSingleClause(colIdx, m_fltDataKind, m_fltDraftOp1, v1, testCl1) Then
                m_fltVal1Box.BorderColor = RGB(220, 38, 38)
                On Error Resume Next
                m_hostFrame.SetFocus
                m_fltDropCondFrame.SetFocus
                m_fltVal1Box.SelStart = 0
                m_fltVal1Box.SelLength = Len(m_fltVal1Box.Value)
                m_fltVal1Box.SetFocus
                On Error GoTo 0
                Beep
                Exit Sub
            End If
        End If
        '
        If has2 Then
            If Not CompileSingleClause(colIdx, m_fltDataKind, m_fltDraftOp2, v2, testCl2) Then
                m_fltVal2Box.BorderColor = RGB(220, 38, 38)
                On Error Resume Next
                m_hostFrame.SetFocus
                m_fltDropCondFrame.SetFocus
                m_fltVal2Box.SelStart = 0
                m_fltVal2Box.SelLength = Len(m_fltVal2Box.Value)
                m_fltVal2Box.SetFocus
                On Error GoTo 0
                Beep
                Exit Sub
            End If
        End If
        '
        CloseFilterDropdown
        ResetColumnFilterSpec colIdx
        With m_cols(colIdx)
            .HasCondFilter = True
            .CondDataKind = m_fltDataKind
            .CondJoinOr = m_fltDraftJoinOr
            If has1 And has2 Then
                .CondOp1 = m_fltDraftOp1
                .CondVal1 = v1
                .CondOp2 = m_fltDraftOp2
                .CondVal2 = v2
                .CondSummary = FormatSingleClauseSummary(m_fltDataKind, m_fltDraftOp1, v1) _
                    & IIf(m_fltDraftJoinOr, " Or ", " And ") _
                    & FormatSingleClauseSummary(m_fltDataKind, m_fltDraftOp2, v2)
            ElseIf has1 Then
                .CondOp1 = m_fltDraftOp1
                .CondVal1 = v1
                .CondOp2 = copNone
                .CondVal2 = vbNullString
                .CondSummary = FormatSingleClauseSummary(m_fltDataKind, m_fltDraftOp1, v1)
            Else
                .CondOp1 = m_fltDraftOp2
                .CondVal1 = v2
                .CondOp2 = copNone
                .CondVal2 = vbNullString
                .CondSummary = FormatSingleClauseSummary(m_fltDataKind, m_fltDraftOp2, v2)
            End If
        End With
        '
        m_topViewRow = 0
        SetScrollVertical 0!
        RequestRefresh DataChanged:=True, LayoutChanged:=True
        RestoreActiveSourceRow activeSrc
        Me.SetFocus
        RaiseEvent FilterChanged(m_viewCount, m_totalRows)
        Exit Sub
    End If
    '
    ' Tab 0 (Values Checklist)
    Dim hasSearchQ As Boolean: hasSearchQ = (LenB(Trim$(m_fltDropSearch.Value)) > 0)
    Dim selKeys() As String
    Dim selCnt As Long, firstLbl As String
    Dim i As Long, itemIdx As Long
    '
    If hasSearchQ Then
        If m_fltDropVisCount > 0 Then ReDim selKeys(0 To m_fltDropVisCount - 1)
        For i = 0 To m_fltDropVisCount - 1
            itemIdx = m_fltDropVisMap(i)
            If m_fltDropChecked(itemIdx) Then
                If selCnt = 0 Then firstLbl = m_fltDropLabels(itemIdx)
                selKeys(selCnt) = m_fltDropKeys(itemIdx)
                selCnt = selCnt + 1
            End If
        Next i
    Else
        If m_fltDropTotalItems > 0 Then ReDim selKeys(0 To m_fltDropTotalItems - 1)
        For i = 0 To m_fltDropTotalItems - 1
            If m_fltDropChecked(i) Then
                If selCnt = 0 Then firstLbl = m_fltDropLabels(i)
                selKeys(selCnt) = m_fltDropKeys(i)
                selCnt = selCnt + 1
            End If
        Next i
    End If
    '
    CloseFilterDropdown
    '
    If Not hasSearchQ And (m_fltDropTotalItems = 0 Or selCnt = m_fltDropTotalItems) Then
        If Not IsColumnFiltered(colIdx) Then
            Me.SetFocus
            Exit Sub
        End If
        ResetColumnFilterSpec colIdx
    Else
        ResetColumnFilterSpec colIdx
        m_cols(colIdx).HasValueSet = True
        m_cols(colIdx).AllowedSetCount = selCnt
        If selCnt > 0 Then
            ReDim Preserve selKeys(0 To selCnt - 1)
            If selCnt > 1 Then
                Dim auxS() As String: ReDim auxS(0 To selCnt - 1)
                SortStringsBinary selKeys, 0, selCnt - 1, auxS
            End If
            m_cols(colIdx).AllowedValues = selKeys
        End If
        '
        If selCnt = 0 Then
            m_cols(colIdx).ValueSetSummary = "(None)"
        ElseIf selCnt = 1 Then
            m_cols(colIdx).ValueSetSummary = firstLbl
        Else
            m_cols(colIdx).ValueSetSummary = "(" & CStr(selCnt) & " selected)"
        End If
    End If
    '
    m_topViewRow = 0
    SetScrollVertical 0!
    RequestRefresh DataChanged:=True, LayoutChanged:=True
    RestoreActiveSourceRow activeSrc
    Me.SetFocus
    RaiseEvent FilterChanged(m_viewCount, m_totalRows)
End Sub

Private Sub ClearSingleColumnFilter(ByVal colIdx As Long)
    CloseFilterDropdown
    If colIdx < 0 Or colIdx >= m_colCount Then Exit Sub
    If Not IsColumnFiltered(colIdx) Then
        Me.SetFocus
        Exit Sub
    End If
    Dim activeSrc As Long: activeSrc = ActiveSourceRow()
    ResetColumnFilterSpec colIdx
    m_topViewRow = 0
    SetScrollVertical 0!
    RequestRefresh DataChanged:=True, LayoutChanged:=True
    RestoreActiveSourceRow activeSrc
    Me.SetFocus
    RaiseEvent FilterChanged(m_viewCount, m_totalRows)
End Sub

'-------------------------------------------------------------------------------
' Dropdown UI Event Sinks (Top Tabs/Search, Checklist, Condition Panel, Op Menu, Bottom Bar)
'-------------------------------------------------------------------------------
Private Sub m_fltDropTopFrame_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
    If m_fltActiveTab = 0 Then
        On Error Resume Next
        m_fltDropSearch.SetFocus
        On Error GoTo 0
    End If
End Sub

Private Sub m_fltDropTopFrame_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleFilterDropdownShellKeyDown KeyCode
End Sub

Private Sub m_fltDropBotFrame_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleFilterDropdownShellKeyDown KeyCode
End Sub

Private Sub m_fltOpMenuFrame_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not m_fltDropOpen Then Exit Sub
    If KeyCode.Value = vbKeyEscape Then
        CloseFilterOpMenu
        On Error Resume Next
        m_hostFrame.SetFocus
        If Not m_fltDropCondFrame Is Nothing Then m_fltDropCondFrame.SetFocus
        On Error GoTo 0
        KeyCode.Value = 0
    End If
End Sub

Private Sub HandleFilterDropdownShellKeyDown(ByVal KeyCode As MSForms.ReturnInteger)
    If Not m_fltDropOpen Then Exit Sub
    Select Case KeyCode.Value
        Case vbKeyEscape
            If m_fltOpMenuTarget <> 0 Then
                CloseFilterOpMenu
            Else
                CloseFilterDropdown
                Me.SetFocus
            End If
            KeyCode.Value = 0
        Case vbKeyReturn
            If m_fltOpMenuTarget <> 0 Then
                CloseFilterOpMenu
            ElseIf m_fltDropMode = dpmColChooser Then
                ApplyColumnChooser False
            Else
                ApplyFilterDropdown
            End If
            KeyCode.Value = 0
    End Select
End Sub

Private Sub m_fltDropSearch_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
End Sub

Private Sub m_fltDropSearch_Change()
    If m_suppressFltSearch Or Not m_fltDropOpen Or m_fltActiveTab <> 0 Then Exit Sub
    RebuildFilterDropView
    m_fltDropHoverVis = -1
    UpdateFilterDropScrollBar
    m_fltDropScrollCarry = 0!
    m_inFltDropScrollSync = True
    m_fltDropListFrame.ScrollTop = 0!
    m_inFltDropScrollSync = False
    UpdateSelectAllVisual
    RenderFilterDropList 0!
End Sub

Private Sub m_fltDropSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not m_fltDropOpen Then Exit Sub
    Select Case KeyCode.Value
        Case vbKeyReturn
            If m_fltDropMode = dpmColChooser Then
                ApplyColumnChooser False
            Else
                ApplyFilterDropdown
            End If
            KeyCode.Value = 0
        Case vbKeyEscape
            If LenB(m_fltDropSearch.Value) > 0 Then
                m_fltDropSearch.Value = vbNullString
            Else
                CloseFilterDropdown
                Me.SetFocus
            End If
            KeyCode.Value = 0
    End Select
End Sub

' Returns: 0 = Values Tab, 1 = Custom Filter Tab, 2 = (Select All) Row, 3 = Search Area, -1 = None
Private Function HitTestFilterTopZone(ByVal X As Single, ByVal Y As Single) As Long
    If m_fltShowTabs Then
        Dim t As Long
        For t = 0 To 1
            If X >= m_fltTabLeft(t) And X <= m_fltTabLeft(t) + m_fltTabW(t) Then
                If Y >= m_fltTabBg(t).Top And Y <= m_fltTabBg(t).Top + m_fltTabBg(t).Height Then
                    HitTestFilterTopZone = t
                    Exit Function
                End If
            End If
        Next t
    End If
    '
    If m_fltActiveTab = 0 Then
        If m_fltDropAllBg.Visible Then
            If Y >= m_fltDropAllBg.Top And Y <= m_fltDropAllBg.Top + m_fltDropAllBg.Height Then
                HitTestFilterTopZone = 2
                Exit Function
            End If
        End If
        If m_fltDropSearchWrap.Visible Then
            If Y >= m_fltDropSearchWrap.Top And Y <= m_fltDropSearchWrap.Top + m_fltDropSearchWrap.Height Then
                HitTestFilterTopZone = 3
                Exit Function
            End If
        End If
    End If
    HitTestFilterTopZone = -1
End Function

Private Sub m_fltDropTopOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_fltDropOpen Then Exit Sub
    If m_fltDropHoverBtn <> -1 Then m_fltDropHoverBtn = -1: PaintFilterDropButtons
    If m_fltHoverCondHit <> -1 Then m_fltHoverCondHit = -1: PaintFilterCondPanel
    '
    Dim zone As Long: zone = HitTestFilterTopZone(X, Y)
    Dim wantTab As Long: wantTab = IIf(zone = 0 Or zone = 1, zone, -1)
    If wantTab <> m_fltHoverTab Then
        m_fltHoverTab = wantTab
        PaintFilterDropTabs
    End If
    '
    If m_fltActiveTab = 0 Then
        Dim wantVis As Long: wantVis = IIf(zone = 2, -2, -1)
        If wantVis <> m_fltDropHoverVis Then
            Dim prevV As Long: prevV = m_fltDropHoverVis
            m_fltDropHoverVis = wantVis
            If prevV >= 0 Then UpdateFilterDropHoverBand m_fltDropListFrame.ScrollTop
            UpdateSelectAllVisual
        End If
    End If
End Sub

Private Sub m_fltDropTopOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_fltDropOpen Or Button <> 1 Then Exit Sub
    If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
    '
    Dim zone As Long: zone = HitTestFilterTopZone(X, Y)
    Select Case zone
        Case 0, 1
            SwitchFilterDropTab zone
        '
        Case 2
            If m_fltDropVisCount <= 0 Then Exit Sub
            Dim allChecked As Boolean: allChecked = True
            Dim v As Long
            For v = 0 To m_fltDropVisCount - 1
                If Not m_fltDropChecked(m_fltDropVisMap(v)) Then
                    allChecked = False
                    Exit For
                End If
            Next v
            Dim targetState As Boolean: targetState = Not allChecked
            For v = 0 To m_fltDropVisCount - 1
                m_fltDropChecked(m_fltDropVisMap(v)) = targetState
            Next v
            UpdateSelectAllVisual
            RenderFilterDropList m_fltDropListFrame.ScrollTop
            If Not m_fltDropSearch Is Nothing Then
                If m_fltDropSearch.Visible Then
                    On Error Resume Next
                    m_fltDropTopFrame.SetFocus
                    m_fltDropSearch.SetFocus
                    On Error GoTo 0
                End If
            End If
        '
        Case 3
            On Error Resume Next
            m_fltDropSearch.SetFocus
            On Error GoTo 0
    End Select
End Sub

Private Sub m_fltDropListFrame_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not m_fltDropOpen Then Exit Sub
    If m_fltDropMode = dpmPickList Then
        If m_inputState.Active And Not m_inputBox Is Nothing Then
            On Error Resume Next
            m_inputParent.SetFocus
            m_inputBox.SetFocus
            On Error GoTo 0
            m_inputBox_KeyDown KeyCode, Shift
        End If
        Exit Sub
    End If
    m_fltDropSearch_KeyDown KeyCode, Shift
End Sub

Private Sub m_fltDropCondFrame_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not m_fltDropOpen Then Exit Sub
    m_fltVal1Box_KeyDown KeyCode, Shift
End Sub

Private Sub m_fltDropListFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                    , ByVal ActionY As MSForms.fmScrollAction _
                                    , ByVal RequestDx As Single _
                                    , ByVal RequestDy As Single _
                                    , ByVal ActualDx As MSForms.ReturnSingle _
                                    , ByVal ActualDy As MSForms.ReturnSingle)
    ActualDx.Value = 0!
    If m_inFltDropScrollSync Or Not m_fltDropOpen Or m_fltActiveTab <> 0 Then Exit Sub
    If ActualDy.Value = 0! Then Exit Sub
    Dim curTop As Single: curTop = m_fltDropListFrame.ScrollTop
    Dim maxTop As Single: maxTop = MaxSng(0!, m_fltDropListFrame.ScrollHeight - m_fltDropListFrame.InsideHeight)
    Dim rawTotalH As Single: rawTotalH = CSng(m_fltDropVisCount) * m_fltDropItemH
    Dim isScaled As Boolean: isScaled = (rawTotalH > MAX_SAFE_SCROLL_PT)
    '
    If ActionY = fmScrollActionLineUp Or ActionY = fmScrollActionLineDown Then
        m_fltDropScrollCarry = 0!
        If Not isScaled Then
            Dim stepped As Single: stepped = Sgn(ActualDy.Value) * m_fltDropItemH
            ActualDy.Value = ClampSng(curTop + stepped, 0!, maxTop) - curTop
        ElseIf maxTop > 0! Then
            Dim maxIdx As Long: maxIdx = MaxLng(1, m_fltDropVisCount - MaxLng(1, Int(m_fltDropListFrame.InsideHeight / m_fltDropItemH)))
            Dim curIdx As Long: curIdx = CLng(Round((curTop / maxTop) * CDbl(maxIdx), 0))
            Dim nItems As Long: nItems = MaxLng(1, CLng(Round(Abs(ActualDy.Value) / m_fltDropItemH, 0)))
            Dim nextIdx As Long: nextIdx = ClampLng(curIdx + CLng(Sgn(ActualDy.Value)) * nItems, 0, maxIdx)
            ActualDy.Value = CSng(CDbl(nextIdx) / CDbl(maxIdx)) * maxTop - curTop
        End If
    ElseIf isScaled And ActionY = fmScrollActionPropertyChange And maxTop > 0! And Abs(ActualDy.Value) < maxTop * 0.5! Then
        Dim maxIdxWh As Long: maxIdxWh = MaxLng(1, m_fltDropVisCount - MaxLng(1, Int(m_fltDropListFrame.InsideHeight / m_fltDropItemH)))
        Dim rawSpan As Double: rawSpan = CDbl(maxIdxWh) * CDbl(m_fltDropItemH)
        If rawSpan > CDbl(maxTop) Then
            If m_fltDropScrollCarry <> 0! And Sgn(ActualDy.Value) <> Sgn(m_fltDropScrollCarry) Then
                m_fltDropScrollCarry = 0!
            End If
            Dim scDy As Single: scDy = CSng(CDbl(ActualDy.Value) * (CDbl(maxTop) / rawSpan)) + m_fltDropScrollCarry
            Dim twDy As Single: twDy = CSng(Fix(CDbl(scDy) * 20#)) * 0.05!
            m_fltDropScrollCarry = scDy - twDy
            ActualDy.Value = ClampSng(curTop + twDy, 0!, maxTop) - curTop
        End If
    Else
        m_fltDropScrollCarry = 0!
    End If
    '
    Dim nextTop As Single: nextTop = ClampSng(curTop + ActualDy.Value, 0!, maxTop)
    If Abs(nextTop - curTop) >= 0.05! And m_fltDropHoverVis >= 0 Then m_fltDropHoverVis = -1
    RenderFilterDropList nextTop
End Sub

Private Sub m_fltDropListOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_fltDropOpen Or m_fltActiveTab <> 0 Then Exit Sub
    If m_fltHoverTab <> -1 Then m_fltHoverTab = -1: PaintFilterDropTabs
    If m_fltDropHoverBtn <> -1 Then m_fltDropHoverBtn = -1: PaintFilterDropButtons
    Dim hitVis As Long: hitVis = HitTestFilterDropItem(Y - m_fltDropListFrame.ScrollTop)
    If hitVis <> m_fltDropHoverVis Then
        Dim wasAll As Boolean: wasAll = (m_fltDropHoverVis = -2)
        m_fltDropHoverVis = hitVis
        If wasAll Then UpdateSelectAllVisual
        UpdateFilterDropHoverBand m_fltDropListFrame.ScrollTop
    End If
End Sub

Private Sub m_fltDropListOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_fltDropOpen Or m_fltActiveTab <> 0 Or Button <> 1 Then Exit Sub
    Dim hitVis As Long: hitVis = HitTestFilterDropItem(Y - m_fltDropListFrame.ScrollTop)
    If hitVis < 0 Or hitVis >= m_fltDropVisCount Then Exit Sub
    Dim itemIdx As Long: itemIdx = m_fltDropVisMap(hitVis)
    If m_fltDropMode = dpmPickList Then
        If m_inputState.Active And Not m_inputBox Is Nothing Then
            m_suppressInputChange = True
            m_inputBox.Value = m_fltDropLabels(itemIdx)
            m_suppressInputChange = False
            CloseFilterDropdown
            CommitActiveInput True, (((Shift And 2) <> 0) Or IsCtrlDown())
            Me.SetFocus
        Else
            CloseFilterDropdown
        End If
        Exit Sub
    End If
    m_fltDropChecked(itemIdx) = Not m_fltDropChecked(itemIdx)
    UpdateSelectAllVisual
    RenderFilterDropList m_fltDropListFrame.ScrollTop
    If Not m_fltDropSearch Is Nothing Then
        If m_fltDropSearch.Visible Then
            On Error Resume Next
            m_fltDropTopFrame.SetFocus
            m_fltDropSearch.SetFocus
            On Error GoTo 0
        End If
    End If
End Sub

Private Function HitTestFilterDropItem(ByVal viewportY As Single) As Long
    If viewportY < 0! Or m_fltDropVisCount <= 0 Or m_fltDropItemH <= 0! Then
        HitTestFilterDropItem = -1
        Exit Function
    End If
    Dim inH As Single: inH = m_fltDropListFrame.InsideHeight
    Dim scaled As Boolean: scaled = (CSng(m_fltDropVisCount) * m_fltDropItemH > MAX_SAFE_SCROLL_PT)
    Dim v As Long
    If Not scaled Then
        v = Int((m_fltDropListFrame.ScrollTop + viewportY) / m_fltDropItemH)
    Else
        Dim maxSc As Single: maxSc = MaxSng(1!, m_fltDropListFrame.ScrollHeight - inH)
        Dim maxTopIdx As Long: maxTopIdx = MaxLng(0, m_fltDropVisCount - MaxLng(1, Int(inH / m_fltDropItemH)))
        Dim firstVis As Long: firstVis = CLng(Round((m_fltDropListFrame.ScrollTop / maxSc) * CDbl(maxTopIdx), 0))
        v = firstVis + Int(viewportY / m_fltDropItemH)
    End If
    If v < 0 Or v >= m_fltDropVisCount Then HitTestFilterDropItem = -1 Else HitTestFilterDropItem = v
End Function

' Returns: 1 = Op1 combo, 2 = And pill, 3 = Or pill, 4 = Op2 combo, -1 = none
Private Function HitTestFilterCondControl(ByVal X As Single, ByVal Y As Single) As Long
    If PointInLabel(m_fltOp1Bg, X, Y) Then
        HitTestFilterCondControl = 1
    ElseIf PointInLabel(m_fltAndBg, X, Y) Then
        HitTestFilterCondControl = 2
    ElseIf PointInLabel(m_fltOrBg, X, Y) Then
        HitTestFilterCondControl = 3
    ElseIf PointInLabel(m_fltOp2Bg, X, Y) Then
        HitTestFilterCondControl = 4
    Else
        HitTestFilterCondControl = -1
    End If
End Function

Private Function PointInLabel(ByVal lbl As MSForms.Label, ByVal X As Single, ByVal Y As Single) As Boolean
    If lbl Is Nothing Then Exit Function
    PointInLabel = (X >= lbl.Left And X <= lbl.Left + lbl.Width And Y >= lbl.Top And Y <= lbl.Top + lbl.Height)
End Function

Private Sub m_fltDropCondFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                                    , ByVal ActionY As MSForms.fmScrollAction _
                                    , ByVal RequestDx As Single _
                                    , ByVal RequestDy As Single _
                                    , ByVal ActualDx As MSForms.ReturnSingle _
                                    , ByVal ActualDy As MSForms.ReturnSingle)
    If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
End Sub

Private Sub m_fltDropCondOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_fltDropOpen Or m_fltActiveTab <> 1 Then Exit Sub
    If m_fltHoverTab <> -1 Then m_fltHoverTab = -1: PaintFilterDropTabs
    If m_fltDropHoverBtn <> -1 Then m_fltDropHoverBtn = -1: PaintFilterDropButtons
    If m_fltOpHoverIdx <> -1 Then m_fltOpHoverIdx = -1: UpdateFilterOpHoverBand
    '
    Dim hitC As Long: hitC = HitTestFilterCondControl(X, Y)
    If hitC <> m_fltHoverCondHit Then
        m_fltHoverCondHit = hitC
        PaintFilterCondPanel
    End If
End Sub

Private Sub m_fltDropCondOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_fltDropOpen Or m_fltActiveTab <> 1 Or Button <> 1 Then Exit Sub
    Dim hitC As Long: hitC = HitTestFilterCondControl(X, Y)
    Select Case hitC
        Case 1
            OpenFilterOpMenu 1
        Case 2
            CloseFilterOpMenu
            If m_fltDraftJoinOr Then
                m_fltDraftJoinOr = False
                PaintFilterCondPanel
            End If
        Case 3
            CloseFilterOpMenu
            If Not m_fltDraftJoinOr Then
                m_fltDraftJoinOr = True
                PaintFilterCondPanel
            End If
        Case 4
            OpenFilterOpMenu 2
        Case Else
            CloseFilterOpMenu
    End Select
End Sub

Private Sub m_fltVal1Box_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
    m_fltVal1Box.BorderColor = m_selectionColor
    m_fltVal2Box.BorderColor = RGB(203, 213, 225)
End Sub

Private Sub m_fltVal2Box_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
    m_fltVal2Box.BorderColor = m_selectionColor
    m_fltVal1Box.BorderColor = RGB(203, 213, 225)
End Sub

Private Sub m_fltVal1Box_Change()
    If m_suppressFltSearch Or Not m_fltDropOpen Then Exit Sub
    If m_fltVal1Box.BorderColor <> m_selectionColor Then m_fltVal1Box.BorderColor = m_selectionColor
End Sub

Private Sub m_fltVal2Box_Change()
    If m_suppressFltSearch Or Not m_fltDropOpen Then Exit Sub
    If m_fltVal2Box.BorderColor <> m_selectionColor Then m_fltVal2Box.BorderColor = m_selectionColor
    If LenB(Trim$(m_fltVal2Box.Value)) > 0 And m_fltDraftOp2 = copNone Then
        If m_fltDraftOp1 = copGreater Or m_fltDraftOp1 = copGreaterEq Then
            m_fltDraftOp2 = copLessEq
        ElseIf m_fltDraftOp1 = copLess Or m_fltDraftOp1 = copLessEq Then
            m_fltDraftOp2 = copGreaterEq
        Else
            m_fltDraftOp2 = DefaultPrimaryOp(m_fltDataKind)
        End If
        PaintFilterCondPanel
    End If
End Sub

Private Sub m_fltVal1Box_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not m_fltDropOpen Then Exit Sub
    Select Case KeyCode.Value
        Case vbKeyReturn
            If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
            ApplyFilterDropdown
            KeyCode.Value = 0
        Case vbKeyEscape
            If m_fltOpMenuTarget <> 0 Then
                CloseFilterOpMenu
            Else
                CloseFilterDropdown
                Me.SetFocus
            End If
            KeyCode.Value = 0
        Case vbKeyTab
            If (Shift And 1) = 0 Then
                CloseFilterOpMenu
                m_fltVal1Box.BorderColor = RGB(203, 213, 225)
                m_fltVal2Box.BorderColor = m_selectionColor
                On Error Resume Next
                m_fltVal2Box.SelStart = 0
                m_fltVal2Box.SelLength = Len(m_fltVal2Box.Value)
                m_fltVal2Box.SetFocus
                On Error GoTo 0
                KeyCode.Value = 0
            End If
    End Select
End Sub

Private Sub m_fltVal2Box_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not m_fltDropOpen Then Exit Sub
    Select Case KeyCode.Value
        Case vbKeyReturn
            If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
            ApplyFilterDropdown
            KeyCode.Value = 0
        Case vbKeyEscape
            If m_fltOpMenuTarget <> 0 Then
                CloseFilterOpMenu
            Else
                CloseFilterDropdown
                Me.SetFocus
            End If
            KeyCode.Value = 0
        Case vbKeyTab
            If (Shift And 1) <> 0 Then
                CloseFilterOpMenu
                m_fltVal2Box.BorderColor = RGB(203, 213, 225)
                m_fltVal1Box.BorderColor = m_selectionColor
                On Error Resume Next
                m_fltVal1Box.SelStart = 0
                m_fltVal1Box.SelLength = Len(m_fltVal1Box.Value)
                m_fltVal1Box.SetFocus
                On Error GoTo 0
                KeyCode.Value = 0
            End If
    End Select
End Sub

Private Sub m_fltOpMenuOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_fltOpMenuTarget = 0 Or m_fltOpItemCount <= 0 Then Exit Sub
    Dim itemH As Single: itemH = SnapY(15.75!)
    Dim hitIdx As Long: hitIdx = Int(Y / itemH)
    If hitIdx < 0 Or hitIdx >= m_fltOpItemCount Then hitIdx = -1
    If hitIdx <> m_fltOpHoverIdx Then
        m_fltOpHoverIdx = hitIdx
        UpdateFilterOpHoverBand
    End If
End Sub

Private Sub m_fltOpMenuOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If m_fltOpMenuTarget = 0 Or Button <> 1 Or m_fltOpItemCount <= 0 Then Exit Sub
    Dim itemH As Single: itemH = SnapY(15.75!)
    Dim hitIdx As Long: hitIdx = Int(Y / itemH)
    If hitIdx < 0 Or hitIdx >= m_fltOpItemCount Then
        CloseFilterOpMenu
        Exit Sub
    End If
    '
    Dim chosenOp As CondOpCode: chosenOp = m_fltOpItemCode(hitIdx)
    Dim wasTarget As Long: wasTarget = m_fltOpMenuTarget
    '
    If chosenOp = copBetweenPreset Then
        m_fltDraftOp1 = copGreaterEq
        m_fltDraftJoinOr = False
        m_fltDraftOp2 = copLessEq
    ElseIf wasTarget = 1 Then
        m_fltDraftOp1 = chosenOp
    Else
        m_fltDraftOp2 = chosenOp
    End If
    '
    CloseFilterOpMenu
    PaintFilterCondPanel
    '
    On Error Resume Next
    m_hostFrame.SetFocus
    m_fltDropCondFrame.SetFocus
    If wasTarget = 2 And m_fltDraftOp2 <> copNone Then
        m_fltVal1Box.BorderColor = RGB(203, 213, 225)
        m_fltVal2Box.BorderColor = m_selectionColor
        m_fltVal2Box.SetFocus
    Else
        m_fltVal2Box.BorderColor = RGB(203, 213, 225)
        m_fltVal1Box.BorderColor = m_selectionColor
        m_fltVal1Box.SetFocus
    End If
    On Error GoTo 0
End Sub

Private Sub m_fltDropBotOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_fltDropOpen Then Exit Sub
    If m_fltHoverTab <> -1 Then m_fltHoverTab = -1: PaintFilterDropTabs
    If m_fltHoverCondHit <> -1 Then m_fltHoverCondHit = -1: PaintFilterCondPanel
    If m_fltDropHoverVis <> -1 Then
        Dim wasAll As Boolean: wasAll = (m_fltDropHoverVis = -2)
        m_fltDropHoverVis = -1
        If wasAll Then UpdateSelectAllVisual Else UpdateFilterDropHoverBand m_fltDropListFrame.ScrollTop
    End If
    Dim hitB As Long: hitB = HitTestFilterDropButton(X, Y)
    If hitB <> m_fltDropHoverBtn Then
        m_fltDropHoverBtn = hitB
        PaintFilterDropButtons
    End If
End Sub

Private Sub m_fltDropBotOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_fltDropOpen Or Button <> 1 Then Exit Sub
    If m_fltOpMenuTarget <> 0 Then CloseFilterOpMenu
    Dim hitB As Long: hitB = HitTestFilterDropButton(X, Y)
    Select Case hitB
        Case 0 ' Clear / Show All
            If m_fltDropMode = dpmColChooser Then
                ApplyColumnChooser True
            Else
                ClearSingleColumnFilter m_fltDropCol
            End If
        Case 1 ' Cancel
            CloseFilterDropdown
            Me.SetFocus
        Case 2 ' OK / Apply
            If m_fltDropMode = dpmColChooser Then
                ApplyColumnChooser False
            Else
                ApplyFilterDropdown
            End If
    End Select
End Sub

Private Function HitTestFilterDropButton(ByVal X As Single, ByVal Y As Single) As Long
    Dim b As Long
    For b = 0 To 2
        If X >= m_fltDropBtnLeft(b) And X <= m_fltDropBtnLeft(b) + m_fltDropBtnW(b) Then
            If Y >= m_fltDropBtnBg(b).Top And Y <= m_fltDropBtnBg(b).Top + m_fltDropBtnBg(b).Height Then
                HitTestFilterDropButton = b
                Exit Function
            End If
        End If
    Next b
    HitTestFilterDropButton = -1
End Function

Private Sub ClearFilterDropHover()
    If m_fltHoverTab <> -1 Then
        m_fltHoverTab = -1
        PaintFilterDropTabs
    End If
    If m_fltHoverCondHit <> -1 Then
        m_fltHoverCondHit = -1
        PaintFilterCondPanel
    End If
    If m_fltOpHoverIdx <> -1 Then
        m_fltOpHoverIdx = -1
        UpdateFilterOpHoverBand
    End If
    If m_fltDropHoverBtn <> -1 Then
        m_fltDropHoverBtn = -1
        PaintFilterDropButtons
    End If
    If m_fltDropHoverVis <> -1 Then
        Dim wasAll As Boolean: wasAll = (m_fltDropHoverVis = -2)
        m_fltDropHoverVis = -1
        If wasAll Then UpdateSelectAllVisual Else UpdateFilterDropHoverBand m_fltDropListFrame.ScrollTop
    End If
End Sub

'===============================================================================
' Picklist Cell Editor, Column Chooser & Lazy Right-Click Context Menus
'===============================================================================
Private Function ParsePickListVariant(ByRef Items As Variant, ByRef outArr() As String) As Long
    If IsEmpty(Items) Or IsNull(Items) Or IsError(Items) Then Exit Function
    Dim rawCap As Long: rawCap = 16
    Dim buf() As String: ReDim buf(0 To rawCap - 1)
    Dim cnt As Long
    '
    If IsObject(Items) Then
        If TypeName(Items) = "Collection" Then
            Dim vIt As Variant
            For Each vIt In Items
                If Not IsError(vIt) And Not IsNull(vIt) And Not IsEmpty(vIt) And Not IsObject(vIt) Then
                    AppendUniquePickItem CStr(vIt), buf, rawCap, cnt
                End If
            Next vIt
        End If
    ElseIf IsArray(Items) Then
        Dim dims As Long: dims = ArrayDimensions(Items)
        Dim i As Long, j As Long
        If dims = 1 Then
            For i = LBound(Items, 1) To UBound(Items, 1)
                If Not IsError(Items(i)) And Not IsNull(Items(i)) And Not IsObject(Items(i)) Then
                    AppendUniquePickItem CStr(Items(i)), buf, rawCap, cnt
                End If
            Next i
        ElseIf dims = 2 Then
            For i = LBound(Items, 1) To UBound(Items, 1)
                For j = LBound(Items, 2) To UBound(Items, 2)
                    If Not IsError(Items(i, j)) And Not IsNull(Items(i, j)) And Not IsObject(Items(i, j)) Then
                        AppendUniquePickItem CStr(Items(i, j)), buf, rawCap, cnt
                    End If
                Next j
            Next i
        End If
    Else
        Dim sRaw As String: sRaw = CStr(Items)
        If LenB(Trim$(sRaw)) > 0 Then
            Dim sep As String
            If InStr(1, sRaw, ";", vbBinaryCompare) > 0 Then
                sep = ";"
            ElseIf InStr(1, sRaw, "|", vbBinaryCompare) > 0 Then
                sep = "|"
            Else
                sep = ","
            End If
            Dim sp() As String: sp = Split(sRaw, sep)
            Dim k As Long
            For k = 0 To UBound(sp)
                AppendUniquePickItem sp(k), buf, rawCap, cnt
            Next k
        End If
    End If
    '
    If cnt > 0 Then
        ReDim Preserve buf(0 To cnt - 1)
        outArr = buf
    End If
    ParsePickListVariant = cnt
End Function

Private Sub AppendUniquePickItem(ByVal rawItem As String _
                               , ByRef buf() As String _
                               , ByRef cap As Long _
                               , ByRef cnt As Long)
    Dim clean As String: clean = Trim$(rawItem)
    If LenB(clean) = 0 Then Exit Sub
    Dim i As Long
    For i = 0 To cnt - 1
        If StrComp(buf(i), clean, vbTextCompare) = 0 Then Exit Sub
    Next i
    If cnt >= cap Then
        cap = cap * 2
        ReDim Preserve buf(0 To cap - 1)
    End If
    buf(cnt) = clean
    cnt = cnt + 1
End Sub

Private Sub OpenPickListPopup(ByVal ViewRow As Long _
                            , ByVal Col As Long _
                            , ByRef curText As String _
                            , ByVal showAllInitially As Boolean)
    If Not m_isInitialized Or m_inputBox Is Nothing Or m_inputParent Is Nothing Then Exit Sub
    If Col < 0 Or Col >= m_colCount Then Exit Sub
    If Not m_cols(Col).HasPickList Or m_cols(Col).PickListCount <= 0 Then Exit Sub
    '
    EnsureFilterDropdownChrome
    SyncFilterDropdownThemeColors
    CloseFilterOpMenu
    '
    m_fltDropMode = dpmPickList
    m_fltDropCol = -1
    m_fltActiveTab = 0
    m_fltShowTabs = False
    m_fltDropHoverVis = -1
    m_fltDropHoverBtn = -1
    m_fltDropItemH = SnapY(16.5!)
    m_fltDropEmptyLbl.Caption = "No matching options"
    m_pickUserNavigated = False
    '
    Dim totalCnt As Long: totalCnt = m_cols(Col).PickListCount
    m_fltDropTotalItems = totalCnt
    ReDim m_fltDropKeys(0 To totalCnt - 1)
    ReDim m_fltDropLabels(0 To totalCnt - 1)
    ReDim m_fltDropChecked(0 To totalCnt - 1)
    Dim i As Long
    For i = 0 To totalCnt - 1
        m_fltDropLabels(i) = m_cols(Col).PickListItems(i)
        m_fltDropKeys(i) = LCase$(m_cols(Col).PickListItems(i))
    Next i
    '
    If Not m_fltDropTopFrame Is Nothing Then m_fltDropTopFrame.Visible = False
    If Not m_fltDropCondFrame Is Nothing Then m_fltDropCondFrame.Visible = False
    If Not m_fltDropBotFrame Is Nothing Then m_fltDropBotFrame.Visible = False
    m_fltDropOpen = True
    '
    If showAllInitially Then
        FilterPickListPopup vbNullString, True, curText
    Else
        FilterPickListPopup curText, True, curText
    End If
End Sub

Private Sub FilterPickListPopup(ByVal queryText As String _
                              , ByVal forceLayout As Boolean _
                              , Optional ByVal initialMatchText As String = vbNullString)
    If Not m_fltDropOpen Or m_fltDropMode <> dpmPickList Or m_inputBox Is Nothing Or m_inputParent Is Nothing Then Exit Sub
    '
    m_fltDropHoverVis = -1
    InvalidateFilterDropPool
    m_fltDropVisCount = 0
    If m_fltDropTotalItems > 0 Then
        ReDim m_fltDropVisMap(0 To m_fltDropTotalItems - 1)
        Dim q As String: q = LCase$(Trim$(queryText))
        Dim i As Long
        If LenB(q) = 0 Then
            For i = 0 To m_fltDropTotalItems - 1
                m_fltDropVisMap(i) = i
            Next i
            m_fltDropVisCount = m_fltDropTotalItems
        Else
            ' Prefix matches first, then substring matches
            For i = 0 To m_fltDropTotalItems - 1
                If Left$(m_fltDropKeys(i), Len(q)) = q Then
                    m_fltDropVisMap(m_fltDropVisCount) = i
                    m_fltDropVisCount = m_fltDropVisCount + 1
                End If
            Next i
            For i = 0 To m_fltDropTotalItems - 1
                If Left$(m_fltDropKeys(i), Len(q)) <> q Then
                    If InStr(1, m_fltDropKeys(i), q, vbBinaryCompare) > 0 Then
                        m_fltDropVisMap(m_fltDropVisCount) = i
                        m_fltDropVisCount = m_fltDropVisCount + 1
                    End If
                End If
            Next i
        End If
    End If
    '
    m_pickSelVisIdx = -1
    Dim matchTarget As String: matchTarget = LCase$(Trim$(IIf(LenB(initialMatchText) > 0, initialMatchText, queryText)))
    If m_fltDropVisCount > 0 Then
        If LenB(matchTarget) > 0 Then
            Dim v As Long
            For v = 0 To m_fltDropVisCount - 1
                If m_fltDropKeys(m_fltDropVisMap(v)) = matchTarget Then
                    m_pickSelVisIdx = v
                    Exit For
                End If
            Next v
            If m_pickSelVisIdx < 0 And LenB(Trim$(queryText)) > 0 Then m_pickSelVisIdx = 0
        End If
    End If
    '
    Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
    Dim hostInH As Single: hostInH = m_hostFrame.InsideHeight
    Dim cellHostX As Single: cellHostX = m_inputParent.Left + (m_inputBox.Left - m_inputParent.ScrollLeft)
    Dim boxTopHost As Single: boxTopHost = m_inputParent.Top + (m_inputBox.Top - m_inputParent.ScrollTop)
    Dim boxBotHost As Single: boxBotHost = boxTopHost + m_inputBox.Height
    '
    Dim maxFitW As Single: maxFitW = MaxSng(60!, hostInW - 3!)
    Dim listW As Single: listW = SnapX(ClampSng(MaxSng(m_inputBox.Width, 108!), MinSng(84!, maxFitW), maxFitW))
    Dim listLeft As Single: listLeft = SnapX(ClampSng(cellHostX, 1.5!, MaxSng(1.5!, hostInW - listW - 1.5!)))
    '
    Dim visRows As Long: visRows = ClampLng(IIf(m_fltDropVisCount > 0, m_fltDropVisCount, 1), 1, 7)
    Dim wantH As Single: wantH = SnapY(CSng(visRows) * m_fltDropItemH + 2.25!)
    Dim spaceBelow As Single: spaceBelow = hostInH - boxBotHost - 1.5!
    Dim spaceAbove As Single: spaceAbove = boxTopHost - 1.5!
    Dim listTop As Single, listH As Single
    If spaceBelow >= wantH Or spaceBelow >= spaceAbove Then
        listH = SnapY(ClampSng(wantH, MinSng(wantH, SnapY(20!)), MaxSng(SnapY(20!), spaceBelow)))
        listTop = SnapY(boxBotHost - m_linePtY)
    Else
        listH = SnapY(ClampSng(wantH, MinSng(wantH, SnapY(20!)), MaxSng(SnapY(20!), spaceAbove)))
        listTop = SnapY(MaxSng(1.5!, boxTopHost - listH + m_linePtY))
    End If
    '
    m_fltDropListFrame.Move listLeft, listTop, listW, listH
    UpdateFilterDropScrollBar
    If m_pickSelVisIdx >= 0 Then
        ScrollPickListIntoView m_pickSelVisIdx
    Else
        m_inFltDropScrollSync = True
        m_fltDropListFrame.ScrollTop = 0!
        m_inFltDropScrollSync = False
    End If
    If Not m_fltDropListFrame.Visible Then m_fltDropListFrame.Visible = True
    m_fltDropListFrame.ZOrder 0
    RenderFilterDropList m_fltDropListFrame.ScrollTop
End Sub

Private Sub ScrollPickListIntoView(ByVal visIdx As Long)
    If visIdx < 0 Or visIdx >= m_fltDropVisCount Or m_fltDropListFrame Is Nothing Then Exit Sub
    Dim inH As Single: inH = m_fltDropListFrame.InsideHeight
    If inH <= 0! Or m_fltDropListFrame.ScrollHeight <= inH + 0.5! Then Exit Sub
    Dim maxTop As Single: maxTop = MaxSng(0!, m_fltDropListFrame.ScrollHeight - inH)
    Dim curTop As Single: curTop = m_fltDropListFrame.ScrollTop
    Dim scaled As Boolean: scaled = (CSng(m_fltDropVisCount) * m_fltDropItemH > MAX_SAFE_SCROLL_PT)
    Dim nextTop As Single: nextTop = curTop
    If Not scaled Then
        Dim itemTop As Single: itemTop = SnapY(CSng(visIdx) * m_fltDropItemH)
        Dim itemBot As Single: itemBot = itemTop + m_fltDropItemH
        If itemTop < curTop Then
            nextTop = ClampSng(itemTop, 0!, maxTop)
        ElseIf itemBot > curTop + inH Then
            nextTop = ClampSng(itemBot - inH, 0!, maxTop)
        End If
    ElseIf maxTop > 0! Then
        Dim visItems As Long: visItems = MaxLng(1, Int(inH / m_fltDropItemH))
        Dim maxTopIdx As Long: maxTopIdx = MaxLng(1, m_fltDropVisCount - visItems)
        Dim firstVis As Long: firstVis = CLng(Round((curTop / maxTop) * CDbl(maxTopIdx), 0))
        Dim targetTopIdx As Long: targetTopIdx = firstVis
        If visIdx < firstVis Then
            targetTopIdx = visIdx
        ElseIf visIdx >= firstVis + visItems Then
            targetTopIdx = ClampLng(visIdx - visItems + 1, 0, maxTopIdx)
        End If
        If targetTopIdx <> firstVis Then
            nextTop = ClampSng(CSng(CDbl(targetTopIdx) / CDbl(maxTopIdx)) * maxTop, 0!, maxTop)
        End If
    End If
    If Abs(nextTop - curTop) >= 0.05! Then
        m_inFltDropScrollSync = True
        m_fltDropListFrame.ScrollTop = nextTop
        m_inFltDropScrollSync = False
    End If
End Sub

Private Sub OpenColumnChooserAt(ByVal prefHostX As Single)
    If m_inputState.Active Then CancelActiveInput True
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
    SetSearchFocused False
    EnsureFilterDropdownChrome
    SyncFilterDropdownThemeColors
    CloseFilterOpMenu
    '
    m_fltDropMode = dpmColChooser
    m_fltDropCol = -1
    m_fltActiveTab = 0
    m_fltShowTabs = False
    m_fltDropHoverVis = -1
    m_fltDropHoverBtn = -1
    m_fltHoverTab = -1
    m_fltHoverCondHit = -1
    m_fltDropItemH = SnapY(17.25!)
    m_fltDropEmptyLbl.Caption = "No matching columns"
    m_fltDropBtnTxt(0).Caption = "All"
    m_fltDropBtnTxt(1).Caption = "Cancel"
    m_fltDropBtnTxt(2).Caption = "Apply"
    '
    m_fltDropTotalItems = m_colCount
    ReDim m_fltDropKeys(0 To m_colCount - 1)
    ReDim m_fltDropLabels(0 To m_colCount - 1)
    ReDim m_fltDropChecked(0 To m_colCount - 1)
    Dim c As Long, hdr As String
    For c = 0 To m_colCount - 1
        hdr = Trim$(m_cols(c).Header)
        If LenB(hdr) = 0 Then hdr = "Column " & CStr(c + 1)
        m_fltDropLabels(c) = hdr
        m_fltDropKeys(c) = LCase$(hdr)
        m_fltDropChecked(c) = (m_cols(c).Visible And m_cols(c).Width > 0!)
    Next c
    '
    m_suppressFltSearch = True
    m_fltDropSearch.Value = vbNullString
    m_suppressFltSearch = False
    RebuildFilterDropView
    '
    Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
    Dim showTools As Boolean: showTools = (m_showToolbar And m_toolbarItems <> lbToolNone)
    Dim hdrTop As Single: hdrTop = SnapY(IIf(showTools, m_toolbarHeight + m_linePtY, 0!))
    m_fltDropAnchorY = SnapY(hdrTop + IIf(m_showHeaders, m_headerHeight, 0!))
    '
    Dim maxFitW As Single: maxFitW = MaxSng(72!, hostInW - 4.5!)
    m_fltDropWidth = SnapX(ClampSng(162!, MinSng(132!, maxFitW), maxFitW))
    Dim targetX As Single: targetX = IIf(prefHostX >= 0!, prefHostX, hostInW - m_fltDropWidth - 4.5!)
    m_fltDropAnchorX = SnapX(ClampSng(targetX, 1.5!, MaxSng(1.5!, hostInW - m_fltDropWidth - 1.5!)))
    '
    m_fltDropOpen = True
    LayoutFilterDropdownFrames True
End Sub

Private Sub ApplyColumnChooser(ByVal showAllCols As Boolean)
    If Not m_fltDropOpen Or m_fltDropMode <> dpmColChooser Then Exit Sub
    Dim c As Long, visCnt As Long
    Dim wantVis() As Boolean: ReDim wantVis(0 To m_colCount - 1)
    For c = 0 To m_colCount - 1
        wantVis(c) = IIf(showAllCols, True, m_fltDropChecked(c))
        If wantVis(c) Then visCnt = visCnt + 1
    Next c
    If visCnt <= 0 Then
        Dim keepCol As Long: keepCol = MaxLng(0, FirstVisibleColumn())
        wantVis(keepCol) = True
    End If
    '
    CloseFilterDropdown
    Me.BeginUpdate
    Dim anyChanged As Boolean
    ' Pass 1: enable newly visible columns first so SanitizeHiddenColumn always sees them
    For c = 0 To m_colCount - 1
        If wantVis(c) Then
            If Not m_cols(c).Visible Or m_cols(c).Width <= 0! Then
                anyChanged = True
                m_cols(c).Visible = True
                If m_cols(c).Width < MIN_COL_WIDTH_PT Then m_cols(c).Width = SnapX(75!)
            End If
        End If
    Next c
    ' Pass 2: hide unchecked columns while preserving their .Width & .FlexWeight
    For c = 0 To m_colCount - 1
        If Not wantVis(c) And m_cols(c).Visible Then
            anyChanged = True
            m_cols(c).Visible = False
            SanitizeHiddenColumn c
        End If
    Next c
    If anyChanged Then
        InvalidateAllSearchCache
        Dim rebChooser As Boolean: rebChooser = (LenB(Trim$(m_globalFilter)) > 0)
        If rebChooser Then m_dirtyFilterEvent = True
        RequestRefresh DataChanged:=rebChooser, LayoutChanged:=True
    End If
    Me.EndUpdate
    Me.SetFocus
End Sub

Private Function TotalVisibleColumns() As Long
    Dim c As Long, cnt As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then cnt = cnt + 1
    Next c
    TotalVisibleColumns = cnt
End Function

Private Function HasHiddenColumns() As Boolean
    Dim c As Long
    For c = 0 To m_colCount - 1
        If Not m_cols(c).Visible Or m_cols(c).Width <= 0! Then
            HasHiddenColumns = True
            Exit Function
        End If
    Next c
End Function

Private Sub EnsureContextMenuChrome()
    If m_ctxMenuBuilt Or m_hostFrame Is Nothing Then Exit Sub
    Set m_ctxMenuFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "CtxMenu", False)
    With m_ctxMenuFrame
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(148, 163, 184)
        .SpecialEffect = fmSpecialEffectFlat
        .ScrollBars = fmScrollBarsNone
        .BackColor = m_backColor
        .TabStop = False
    End With
    Set m_ctxHoverBand = m_ctxMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CtxHov", False)
    InitSolidLine m_ctxHoverBand, m_hoverColor
    Set m_ctxMenuOverlay = CreateHitOverlay(m_ctxMenuFrame, m_ctlPrefix & "CtxHit")
    m_ctxZOrderDirty = True
    m_ctxMenuBuilt = True
End Sub

Private Sub AppendContextMenuEntry(ByVal actKey As String _
                                 , ByVal capText As String _
                                 , ByVal beginGrp As Boolean _
                                 , Optional ByVal shortTxt As String = vbNullString)
    If m_ctxItemCount >= CTX_MENU_MAX_ITEMS Then Exit Sub
    With m_ctxItems(m_ctxItemCount)
        .ActionKey = actKey
        .Caption = capText
        .ShortcutText = shortTxt
        .BeginGroup = (beginGrp And m_ctxItemCount > 0)
    End With
    m_ctxItemCount = m_ctxItemCount + 1
End Sub

Private Sub OpenHeaderContextMenu(ByVal hitCol As Long, ByVal hostX As Single, ByVal hostY As Single)
    If m_clrPickOpen Then CloseColorPicker
    m_ctxIsHeader = True
    m_ctxViewRow = -1
    m_ctxCol = hitCol
    m_ctxItemCount = 0
    '
    If hitCol >= 0 And hitCol < m_colCount Then
        If m_cols(hitCol).Sortable And m_cols(hitCol).ColType <> lbColColorSwatch Then
            AppendContextMenuEntry "_sort_asc", "Sort Ascending", False
            AppendContextMenuEntry "_sort_desc", "Sort Descending", False
        End If
    End If
    If m_sortCount > 0 Then
        AppendContextMenuEntry "_sort_clr", "Clear Sort", False
    End If
    '
    Dim thisColFlt As Boolean
    If hitCol >= 0 And hitCol < m_colCount Then thisColFlt = IsColumnFiltered(hitCol)
    Dim totalFltCols As Long, fc As Long
    For fc = 0 To m_colCount - 1
        If IsColumnFiltered(fc) Then totalFltCols = totalFltCols + 1
    Next fc
    Dim hasOtherFlt As Boolean: hasOtherFlt = (LenB(Trim$(m_globalFilter)) > 0 Or totalFltCols > IIf(thisColFlt, 1, 0))
    If thisColFlt And hasOtherFlt Then
        AppendContextMenuEntry "_flt_clr_col", "Clear Column Filter", True
        AppendContextMenuEntry "_flt_clr", "Clear All Filters", False, "Esc"
    ElseIf thisColFlt Then
        AppendContextMenuEntry "_flt_clr_col", "Clear Filter", True, "Esc"
    ElseIf hasOtherFlt Then
        AppendContextMenuEntry "_flt_clr", "Clear Filters", True, "Esc"
    End If
    '
    Dim totVis As Long: totVis = TotalVisibleColumns()
    Dim freezeGrpPending As Boolean: freezeGrpPending = True
    If hitCol >= 0 And hitCol < m_colCount And totVis > 1 Then
        Dim targetHdrFrz As Long: targetHdrFrz = ComputeFreezeLeftCount(hitCol, False)
        If targetHdrFrz > 0 And m_frozenColumns <> targetHdrFrz Then
            AppendContextMenuEntry "_frz_left", "Freeze to Left", freezeGrpPending
            freezeGrpPending = False
        End If
    End If
    If m_frozenColumns > 0 Then
        AppendContextMenuEntry "_unfreeze", "Unfreeze Panes", freezeGrpPending
    End If
    '
    Dim fitGrp As Boolean: fitGrp = True
    If IsVisibleCol(hitCol) Then
        AppendContextMenuEntry "_autofit_col", "AutoFit Column", fitGrp
        fitGrp = False
    End If
    AppendContextMenuEntry "_autofit_all", "AutoFit All Columns", fitGrp
    '
    Dim visGrp As Boolean: visGrp = True
    If hitCol >= 0 And hitCol < m_colCount And totVis > 1 Then
        AppendContextMenuEntry "_hide_col", "Hide Column", visGrp
        visGrp = False
    End If
    If HasHiddenColumns() Then
        AppendContextMenuEntry "_show_all_cols", "Show All Columns", visGrp
        visGrp = False
    End If
    AppendContextMenuEntry "_col_chooser", "Column Chooser...", visGrp
    If m_showSummaryRow Or HasAnyColumnSummary() Then
        AppendContextMenuEntry "_toggle_summary", IIf(m_showSummaryRow, "Hide Total Row", "Show Total Row"), False
    End If
    '
    Dim cancelMenu As Boolean
    RaiseEvent BeforeContextMenu(True, -1, hitCol, cancelMenu)
    If cancelMenu Or m_ctxItemCount <= 0 Then
        m_ctxItemCount = 0
        Exit Sub
    End If
    ShowContextMenuAtHostPos hostX, hostY
End Sub

Private Sub OpenCellContextMenu(ByVal vRow As Long, ByVal hitCol As Long, ByVal hostX As Single, ByVal hostY As Single)
    If vRow < 0 Or vRow >= m_viewCount Or hitCol < 0 Or hitCol >= m_colCount Then Exit Sub
    If m_clrPickOpen Then CloseColorPicker
    m_ctxIsHeader = False
    m_ctxViewRow = vRow
    m_ctxCol = hitCol
    m_ctxItemCount = 0
    '
    AppendContextMenuEntry "_copy", "Copy", False, "Ctrl+C"
    AppendContextMenuEntry "_copy_hdr", "Copy with Headers", False
    '
    If Not m_locked Then
        Dim hasEditCol As Boolean, hasColorEditCol As Boolean, ec As Long
        If Me.HasCellSelection Then
            For ec = m_selCol1 To m_selCol2
                If m_cols(ec).Visible And m_cols(ec).Editable Then
                    If m_cols(ec).ColType <> lbColColorSwatch Then hasEditCol = True
                    If m_cols(ec).ColType = lbColColorBadge Or m_cols(ec).ColType = lbColColorSwatch Then
                        hasColorEditCol = True
                    End If
                End If
            Next ec
        Else
            hasEditCol = (m_cols(hitCol).Editable And m_cols(hitCol).ColType <> lbColColorSwatch)
            hasColorEditCol = (m_cols(hitCol).Editable And (m_cols(hitCol).ColType = lbColColorBadge Or m_cols(hitCol).ColType = lbColColorSwatch))
        End If
        If hasEditCol Then AppendContextMenuEntry "_paste", "Paste", False, "Ctrl+V"
        If hasColorEditCol Then AppendContextMenuEntry "_pick_color", "Pick Color...", False
        If Me.CanUndo Then AppendContextMenuEntry "_undo", "Undo", False, "Ctrl+Z"
    End If
    '
    Dim fltGrp As Boolean: fltGrp = True
    If m_cols(hitCol).ColType <> lbColColorSwatch Then
        Dim srcRow As Long: srcRow = m_viewMap(vRow)
        Dim cellDisp As String: cellDisp = GetCachedCellDisplay(srcRow, hitCol)
        Dim previewTxt As String
        If LenB(cellDisp) = 0 Then
            previewTxt = "(Blanks)"
        ElseIf Len(cellDisp) > 20 Then
            previewTxt = """" & Left$(cellDisp, 18) & "..."""
        Else
            previewTxt = """" & cellDisp & """"
        End If
        AppendContextMenuEntry "_flt_eq", "Filter to " & previewTxt, fltGrp
        fltGrp = False
        AppendContextMenuEntry "_flt_ne", "Exclude " & previewTxt, False
    End If
    Dim cellColFlt As Boolean: cellColFlt = IsColumnFiltered(hitCol)
    Dim fltColsCnt As Long, fcCell As Long
    For fcCell = 0 To m_colCount - 1
        If IsColumnFiltered(fcCell) Then fltColsCnt = fltColsCnt + 1
    Next fcCell
    Dim hasOtherCellFlt As Boolean: hasOtherCellFlt = (LenB(Trim$(m_globalFilter)) > 0 Or fltColsCnt > IIf(cellColFlt, 1, 0))
    If cellColFlt And hasOtherCellFlt Then
        AppendContextMenuEntry "_flt_clr_col", "Clear Column Filter", fltGrp
        fltGrp = False
        AppendContextMenuEntry "_flt_clr", "Clear All Filters", False, "Esc"
    ElseIf cellColFlt Then
        AppendContextMenuEntry "_flt_clr_col", "Clear Filter", fltGrp, "Esc"
    ElseIf hasOtherCellFlt Then
        AppendContextMenuEntry "_flt_clr", "Clear Filters", fltGrp, "Esc"
    End If
    '
    Dim totVisCell As Long: totVisCell = TotalVisibleColumns()
    Dim frzCellGrp As Boolean: frzCellGrp = True
    If totVisCell > 1 Then
        Dim targetCellFrz As Long: targetCellFrz = ComputeFreezeLeftCount(hitCol, False)
        If targetCellFrz > 0 And m_frozenColumns <> targetCellFrz Then
            AppendContextMenuEntry "_frz_left", "Freeze to Left", frzCellGrp
            frzCellGrp = False
        End If
    End If
    If m_frozenColumns > 0 Then
        AppendContextMenuEntry "_unfreeze", "Unfreeze Panes", frzCellGrp
    End If
    '
    Dim cancelMenu As Boolean
    RaiseEvent BeforeContextMenu(False, vRow, hitCol, cancelMenu)
    If cancelMenu Or m_ctxItemCount <= 0 Then
        m_ctxItemCount = 0
        Exit Sub
    End If
    ShowContextMenuAtHostPos hostX, hostY
End Sub

Private Sub ShowContextMenuAtHostPos(ByVal hostX As Single, ByVal hostY As Single)
    EnsureContextMenuChrome
    EnsureMeasureLabel
    '
    Dim itemH As Single: itemH = SnapY(16.5!)
    Dim grpPad As Single: grpPad = SnapY(5.25!)
    Dim curY As Single: curY = SnapY(2.25!)
    Dim maxCapW As Single: maxCapW = 84!
    Dim maxShortW As Single: maxShortW = 0!
    '
    SyncToolbarFont m_measureLabel
    Dim i As Long
    For i = 0 To m_ctxItemCount - 1
        If m_ctxItems(i).BeginGroup Then curY = SnapY(curY + grpPad)
        m_ctxItems(i).TopPt = curY
        m_ctxItems(i).HeightPt = itemH
        curY = SnapY(curY + itemH)
        '
        m_measureLabel.Caption = m_ctxItems(i).Caption
        If m_measureLabel.Width > maxCapW Then maxCapW = m_measureLabel.Width
        If LenB(m_ctxItems(i).ShortcutText) > 0 Then
            m_measureLabel.Caption = m_ctxItems(i).ShortcutText
            If m_measureLabel.Width > maxShortW Then maxShortW = m_measureLabel.Width
        End If
    Next i
    SyncLabelFont m_measureLabel
    '
    Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
    Dim hostInH As Single: hostInH = m_hostFrame.InsideHeight
    Dim shortAllowance As Single: shortAllowance = IIf(maxShortW > 0!, maxShortW + 15!, 0!)
    Dim rawMenuW As Single: rawMenuW = SnapX(maxCapW + shortAllowance + 18!)
    Dim maxFitW As Single: maxFitW = MaxSng(72!, hostInW - 3!)
    Dim menuW As Single: menuW = SnapX(ClampSng(rawMenuW, MinSng(118!, maxFitW), MinSng(240!, maxFitW)))
    Dim totalContentH As Single: totalContentH = SnapY(curY + 2.25!)
    Dim maxFitH As Single: maxFitH = MaxSng(SnapY(28!), hostInH - 3!)
    Dim menuH As Single: menuH = SnapY(MinSng(totalContentH + 1.5!, maxFitH))
    '
    Dim menuLeft As Single: menuLeft = SnapX(ClampSng(hostX, 1.5!, MaxSng(1.5!, hostInW - menuW - 1.5!)))
    Dim menuTop As Single
    If hostY + menuH <= hostInH - 1.5! Then
        menuTop = SnapY(MaxSng(1.5!, hostY))
    ElseIf hostY - menuH >= 1.5! Then
        menuTop = SnapY(hostY - menuH)
    Else
        menuTop = SnapY(ClampSng(hostY, 1.5!, MaxSng(1.5!, hostInH - menuH - 1.5!)))
    End If
    '
    m_ctxMenuFrame.BackColor = m_backColor
    m_ctxMenuFrame.Move menuLeft, menuTop, menuW, menuH
    If totalContentH > m_ctxMenuFrame.InsideHeight + 0.5! Then
        m_ctxMenuFrame.ScrollBars = fmScrollBarsVertical
        m_ctxMenuFrame.ScrollHeight = totalContentH
    Else
        m_ctxMenuFrame.ScrollBars = fmScrollBarsNone
        m_ctxMenuFrame.ScrollHeight = 0!
    End If
    m_ctxMenuFrame.ScrollTop = 0!
    '
    Dim inW As Single: inW = MaxSng(40!, m_ctxMenuFrame.InsideWidth)
    Dim shColW As Single: shColW = IIf(maxShortW > 0!, SnapX(MaxSng(24!, maxShortW + 4.5!)), 0!)
    Dim txtOffY As Single: txtOffY = SnapY(MaxSng(1.5!, (itemH - 11.25!) / 2!))
    For i = 0 To CTX_MENU_MAX_ITEMS - 1
        If i < m_ctxItemCount Then
            If m_ctxItems(i).BeginGroup Then
                If m_ctxSepLines(i) Is Nothing Then
                    Set m_ctxSepLines(i) = m_ctxMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CtxSep_" & i, False)
                    InitSolidLine m_ctxSepLines(i), m_gridLineColor
                    m_ctxZOrderDirty = True
                End If
                MoveControlIfNeeded m_ctxSepLines(i), SnapX(6!), SnapY(m_ctxItems(i).TopPt - grpPad / 2!), MaxSng(12!, inW - 12!), m_linePtY
                If m_ctxSepLines(i).BackColor <> m_gridLineColor Then m_ctxSepLines(i).BackColor = m_gridLineColor
                If Not m_ctxSepLines(i).Visible Then m_ctxSepLines(i).Visible = True
            ElseIf Not m_ctxSepLines(i) Is Nothing Then
                If m_ctxSepLines(i).Visible Then m_ctxSepLines(i).Visible = False
            End If
            '
            If m_ctxItemLbls(i) Is Nothing Then
                Set m_ctxItemLbls(i) = m_ctxMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CtxTxt_" & i, False)
                With m_ctxItemLbls(i)
                    .BackStyle = fmBackStyleTransparent
                    .BorderStyle = fmBorderStyleNone
                    .WordWrap = False
                    SyncToolbarFont m_ctxItemLbls(i)
                End With
                m_ctxZOrderDirty = True
            End If
            Dim hasSh As Boolean: hasSh = (LenB(m_ctxItems(i).ShortcutText) > 0)
            Dim shW As Single: shW = IIf(hasSh, MinSng(shColW, MaxSng(24!, inW * 0.48!)), 0!)
            Dim capW As Single: capW = MaxSng(20!, inW - 15! - shW)
            With m_ctxItemLbls(i)
                MoveControlIfNeeded m_ctxItemLbls(i), SnapX(7.5!), SnapY(m_ctxItems(i).TopPt + txtOffY), capW, 18!
                If .Caption <> m_ctxItems(i).Caption Then .Caption = m_ctxItems(i).Caption
                If .ForeColor <> m_foreColor Then .ForeColor = m_foreColor
                If Not .Visible Then .Visible = True
            End With
            '
            If hasSh Then
                If m_ctxShortLbls(i) Is Nothing Then
                    Set m_ctxShortLbls(i) = m_ctxMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CtxSh_" & i, False)
                    With m_ctxShortLbls(i)
                        .BackStyle = fmBackStyleTransparent
                        .BorderStyle = fmBorderStyleNone
                        .TextAlign = fmTextAlignRight
                        .WordWrap = False
                        SyncToolbarFont m_ctxShortLbls(i)
                    End With
                    m_ctxZOrderDirty = True
                End If
                With m_ctxShortLbls(i)
                    MoveControlIfNeeded m_ctxShortLbls(i), SnapX(inW - shW - 6!), SnapY(m_ctxItems(i).TopPt + txtOffY), shW, 18!
                    If .Caption <> m_ctxItems(i).ShortcutText Then .Caption = m_ctxItems(i).ShortcutText
                    If .ForeColor <> m_footerForeColor Then .ForeColor = m_footerForeColor
                    If Not .Visible Then .Visible = True
                End With
            ElseIf Not m_ctxShortLbls(i) Is Nothing Then
                If m_ctxShortLbls(i).Visible Then m_ctxShortLbls(i).Visible = False
            End If
        Else
            If Not m_ctxSepLines(i) Is Nothing Then
                If m_ctxSepLines(i).Visible Then m_ctxSepLines(i).Visible = False
            End If
            If Not m_ctxItemLbls(i) Is Nothing Then
                If m_ctxItemLbls(i).Visible Then m_ctxItemLbls(i).Visible = False
            End If
            If Not m_ctxShortLbls(i) Is Nothing Then
                If m_ctxShortLbls(i).Visible Then m_ctxShortLbls(i).Visible = False
            End If
        End If
    Next i
    '
    MoveControlIfNeeded m_ctxMenuOverlay, 0!, 0!, inW, MaxSng(m_ctxMenuFrame.InsideHeight, totalContentH)
    If m_ctxZOrderDirty Then
        m_ctxHoverBand.ZOrder 0
        For i = 0 To CTX_MENU_MAX_ITEMS - 1
            If Not m_ctxSepLines(i) Is Nothing Then m_ctxSepLines(i).ZOrder 0
            If Not m_ctxItemLbls(i) Is Nothing Then m_ctxItemLbls(i).ZOrder 0
            If Not m_ctxShortLbls(i) Is Nothing Then m_ctxShortLbls(i).ZOrder 0
        Next i
        m_ctxMenuOverlay.ZOrder 0
        m_ctxZOrderDirty = False
    End If
    '
    m_ctxHoverIdx = -1
    m_ctxHoverBand.Visible = False
    m_ctxMenuOpen = True
    m_ctxMenuFrame.Visible = True
    m_ctxMenuFrame.ZOrder 0
End Sub

Private Sub CloseAllPopups()
    If m_fltDropOpen Then CloseFilterDropdown
    If m_ctxMenuOpen Then CloseContextMenu
    If m_clrPickOpen Then CloseColorPicker
End Sub

Private Sub ClearOpenPopupHovers()
    If m_ctxMenuOpen And m_ctxHoverIdx <> -1 Then SetContextMenuHoverIdx -1
    If m_clrPickOpen Then
        If m_clrHoverIdx <> -1 Then SetColorSwatchHover -1
        If m_clrHoverApply Then
            m_clrHoverApply = False
            PaintColorApplyBtn
        End If
    End If
End Sub

Private Sub CloseContextMenu()
    If Not m_ctxMenuOpen Then Exit Sub
    m_ctxMenuOpen = False
    m_ctxHoverIdx = -1
    If Not m_ctxHoverBand Is Nothing Then m_ctxHoverBand.Visible = False
    If Not m_ctxMenuFrame Is Nothing Then m_ctxMenuFrame.Visible = False
End Sub

Private Sub SetContextMenuHoverIdx(ByVal newIdx As Long)
    If newIdx = m_ctxHoverIdx Then Exit Sub
    m_ctxHoverIdx = newIdx
    If Not m_ctxMenuBuilt Or m_ctxHoverBand Is Nothing Then Exit Sub
    If newIdx < 0 Or newIdx >= m_ctxItemCount Then
        If m_ctxHoverBand.Visible Then m_ctxHoverBand.Visible = False
    Else
        Dim inW As Single: inW = MaxSng(40!, m_ctxMenuFrame.InsideWidth)
        If m_ctxHoverBand.BackColor <> m_hoverColor Then m_ctxHoverBand.BackColor = m_hoverColor
        MoveControlIfNeeded m_ctxHoverBand, 0!, m_ctxItems(newIdx).TopPt, inW, m_ctxItems(newIdx).HeightPt
        If Not m_ctxHoverBand.Visible Then m_ctxHoverBand.Visible = True
        If m_ctxMenuFrame.ScrollBars <> fmScrollBarsNone Then
            Dim inH As Single: inH = m_ctxMenuFrame.InsideHeight
            Dim curTop As Single: curTop = m_ctxMenuFrame.ScrollTop
            Dim maxTop As Single: maxTop = MaxSng(0!, m_ctxMenuFrame.ScrollHeight - inH)
            Dim iTop As Single: iTop = m_ctxItems(newIdx).TopPt
            Dim iBot As Single: iBot = iTop + m_ctxItems(newIdx).HeightPt
            If iTop < curTop Then
                m_ctxMenuFrame.ScrollTop = ClampSng(iTop, 0!, maxTop)
            ElseIf iBot > curTop + inH Then
                m_ctxMenuFrame.ScrollTop = ClampSng(iBot - inH, 0!, maxTop)
            End If
        End If
    End If
End Sub

Private Function HitTestContextMenuItem(ByVal canvasY As Single) As Long
    Dim i As Long
    For i = 0 To m_ctxItemCount - 1
        If canvasY >= m_ctxItems(i).TopPt And canvasY <= m_ctxItems(i).TopPt + m_ctxItems(i).HeightPt Then
            HitTestContextMenuItem = i
            Exit Function
        End If
    Next i
    HitTestContextMenuItem = -1
End Function

Private Sub m_ctxMenuOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_ctxMenuOpen Then Exit Sub
    SetContextMenuHoverIdx HitTestContextMenuItem(Y)
End Sub

Private Sub m_ctxMenuOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_ctxMenuOpen Then Exit Sub
    If Button <> 1 Then
        CloseContextMenu
        Me.SetFocus
        Exit Sub
    End If
    Dim hitIdx As Long: hitIdx = HitTestContextMenuItem(Y)
    If hitIdx >= 0 And hitIdx < m_ctxItemCount Then
        ExecuteContextMenuItem hitIdx
    End If
End Sub

Private Sub ExecuteContextMenuItem(ByVal itemIdx As Long)
    If itemIdx < 0 Or itemIdx >= m_ctxItemCount Then Exit Sub
    Dim actKey As String: actKey = m_ctxItems(itemIdx).ActionKey
    Dim vRow As Long: vRow = m_ctxViewRow
    Dim colIdx As Long: colIdx = m_ctxCol
    Dim menuLeftHost As Single: menuLeftHost = -1!
    Dim menuTopHost As Single: menuTopHost = -1!
    If m_ctxMenuBuilt And Not m_ctxMenuFrame Is Nothing Then
        menuLeftHost = m_ctxMenuFrame.Left
        menuTopHost = m_ctxMenuFrame.Top
    End If
    CloseContextMenu
    '
    Select Case actKey
        Case "_copy"
            CopySelectionToClipboard False
            Me.SetFocus
        Case "_copy_hdr"
            CopySelectionToClipboard True
            Me.SetFocus
        Case "_paste"
            PasteFromClipboard
            Me.SetFocus
        Case "_pick_color"
            OpenColorPickerForCell vRow, colIdx, menuLeftHost, menuTopHost
        Case "_undo"
            Undo
            Me.SetFocus
        Case "_flt_eq"
            If vRow >= 0 And vRow < m_viewCount And colIdx >= 0 And colIdx < m_colCount Then
                ApplyQuickCellValueFilter colIdx, GetCachedCellDisplay(m_viewMap(vRow), colIdx), False
            End If
            Me.SetFocus
        Case "_flt_ne"
            If vRow >= 0 And vRow < m_viewCount And colIdx >= 0 And colIdx < m_colCount Then
                ApplyQuickCellValueFilter colIdx, GetCachedCellDisplay(m_viewMap(vRow), colIdx), True
            End If
            Me.SetFocus
        Case "_flt_clr_col"
            If colIdx >= 0 And colIdx < m_colCount Then ClearSingleColumnFilter colIdx
            Me.SetFocus
        Case "_flt_clr"
            ClearFilters
            Me.SetFocus
        Case "_sort_asc"
            If colIdx >= 0 And colIdx < m_colCount Then SortBy colIdx, lbSortAscending, False
            Me.SetFocus
        Case "_sort_desc"
            If colIdx >= 0 And colIdx < m_colCount Then SortBy colIdx, lbSortDescending, False
            Me.SetFocus
        Case "_sort_clr"
            ClearSort
            Me.SetFocus
        Case "_frz_left"
            If colIdx >= 0 And colIdx < m_colCount Then
                Dim frzLeftCnt As Long: frzLeftCnt = ComputeFreezeLeftCount(colIdx, False)
                If frzLeftCnt > 0 Then Me.FrozenColumns = frzLeftCnt
            End If
            Me.SetFocus
        Case "_unfreeze"
            Me.FrozenColumns = 0
            Me.SetFocus
        Case "_autofit_col"
            If colIdx >= 0 And colIdx < m_colCount Then AutoFitColumns colIdx
            Me.SetFocus
        Case "_autofit_all"
            AutoFitColumns -1
            Me.SetFocus
        Case "_hide_col"
            If colIdx >= 0 And colIdx < m_colCount And TotalVisibleColumns() > 1 Then
                Me.ColumnVisible(colIdx) = False
            End If
            Me.SetFocus
        Case "_show_all_cols"
            Me.BeginUpdate
            Dim sc As Long, hadHidden As Boolean
            For sc = 0 To m_colCount - 1
                If Not m_cols(sc).Visible Or m_cols(sc).Width <= 0! Then
                    m_cols(sc).Visible = True
                    If m_cols(sc).Width < MIN_COL_WIDTH_PT Then m_cols(sc).Width = SnapX(75!)
                    hadHidden = True
                End If
            Next sc
            If hadHidden Then
                InvalidateAllSearchCache
                Dim rebShowAll As Boolean: rebShowAll = (LenB(Trim$(m_globalFilter)) > 0)
                If rebShowAll Then m_dirtyFilterEvent = True
                RequestRefresh DataChanged:=rebShowAll, LayoutChanged:=True
            End If
            Me.EndUpdate
            Me.SetFocus
        Case "_col_chooser"
            OpenColumnChooserAt menuLeftHost
        Case "_toggle_summary"
            Me.ShowSummaryRow = Not m_showSummaryRow
            Me.SetFocus
        Case Else
            Me.SetFocus
            RaiseEvent ContextMenuClick(actKey, vRow, colIdx)
    End Select
End Sub

Private Sub ApplyQuickCellValueFilter(ByVal colIdx As Long, ByVal dispValue As String, ByVal isExclude As Boolean)
    If colIdx < 0 Or colIdx >= m_colCount Then Exit Sub
    Dim activeSrc As Long: activeSrc = ActiveSourceRow()
    Dim targetKey As String: targetKey = LCase$(dispValue)
    '
    If Not isExclude Then
        ResetColumnFilterSpec colIdx
        Dim oneArr(0 To 0) As String
        oneArr(0) = targetKey
        With m_cols(colIdx)
            .HasValueSet = True
            .AllowedSetCount = 1
            .AllowedValues = oneArr
            .ValueSetSummary = IIf(LenB(dispValue) = 0, "(Blanks)", dispValue)
        End With
    Else
        EnsureProjectionCurrent
        EnsureDisplayCache
        Dim hashSz As Long: hashSz = 256
        Do While hashSz < m_viewCount * 2 And hashSz < 65536
            hashSz = hashSz * 2
        Loop
        Dim hashMask As Long: hashMask = hashSz - 1
        Dim heads() As Long: ReDim heads(0 To hashSz - 1)
        Dim hi As Long
        For hi = 0 To hashSz - 1
            heads(hi) = -1
        Next hi
        Dim cap As Long: cap = MaxLng(16, MinLng(m_viewCount + 1, 256))
        Dim keepKeys() As String: ReDim keepKeys(0 To cap - 1)
        Dim nextIdx() As Long: ReDim nextIdx(0 To cap - 1)
        Dim keepCnt As Long, firstDisp As String
        Dim v As Long, dStr As String, kLow As String, hSlot As Long, probe As Long, isDup As Boolean
        For v = 0 To m_viewCount - 1
            dStr = GetCachedCellDisplay(m_viewMap(v), colIdx)
            kLow = LCase$(dStr)
            If StrComp(kLow, targetKey, vbBinaryCompare) <> 0 Then
                hSlot = HashFilterKey(kLow) And hashMask
                probe = heads(hSlot)
                isDup = False
                Do While probe >= 0
                    If StrComp(keepKeys(probe), kLow, vbBinaryCompare) = 0 Then
                        isDup = True
                        Exit Do
                    End If
                    probe = nextIdx(probe)
                Loop
                If Not isDup Then
                    If keepCnt >= cap Then
                        cap = cap * 2
                        ReDim Preserve keepKeys(0 To cap - 1)
                        ReDim Preserve nextIdx(0 To cap - 1)
                    End If
                    If keepCnt = 0 Then firstDisp = IIf(LenB(dStr) = 0, "(Blanks)", dStr)
                    keepKeys(keepCnt) = kLow
                    nextIdx(keepCnt) = heads(hSlot)
                    heads(hSlot) = keepCnt
                    keepCnt = keepCnt + 1
                End If
            End If
        Next v
        '
        ResetColumnFilterSpec colIdx
        With m_cols(colIdx)
            .HasValueSet = True
            .AllowedSetCount = keepCnt
            If keepCnt > 0 Then
                ReDim Preserve keepKeys(0 To keepCnt - 1)
                If keepCnt > 1 Then
                    Dim auxEx() As String: ReDim auxEx(0 To keepCnt - 1)
                    SortStringsBinary keepKeys, 0, keepCnt - 1, auxEx
                End If
                .AllowedValues = keepKeys
                .ValueSetSummary = IIf(keepCnt = 1, firstDisp, "(" & CStr(keepCnt) & " selected)")
            Else
                .ValueSetSummary = "(None)"
            End If
        End With
    End If
    '
    m_topViewRow = 0
    If m_isInitialized And m_updateDepth = 0 Then SetScrollVertical 0!
    RequestRefresh DataChanged:=True, LayoutChanged:=True
    If m_updateDepth = 0 Then
        RestoreActiveSourceRow activeSrc
        RaiseEvent FilterChanged(m_viewCount, m_totalRows)
    Else
        m_dirtyFilterEvent = True
    End If
End Sub

'-------------------------------------------------------------------------------
' Host-Independent Native Color Picker Popup (Swatches + #RRGGBB / R,G,B Input)
'-------------------------------------------------------------------------------
Private Sub InitColorPaletteTable()
    ' Row 1: Vivid modern UI accents (matches demo badge palette)
    m_clrPalette(0) = RGB(59, 130, 246)
    m_clrPalette(1) = RGB(16, 185, 129)
    m_clrPalette(2) = RGB(245, 158, 11)
    m_clrPalette(3) = RGB(239, 68, 68)
    m_clrPalette(4) = RGB(139, 92, 246)
    m_clrPalette(5) = RGB(236, 72, 153)
    ' Row 2: Secondary vibrant accents
    m_clrPalette(6) = RGB(14, 165, 233)
    m_clrPalette(7) = RGB(20, 184, 166)
    m_clrPalette(8) = RGB(132, 204, 22)
    m_clrPalette(9) = RGB(249, 115, 22)
    m_clrPalette(10) = RGB(99, 102, 241)
    m_clrPalette(11) = RGB(244, 63, 94)
    ' Row 3: Deep executive tones
    m_clrPalette(12) = RGB(29, 78, 216)
    m_clrPalette(13) = RGB(21, 128, 61)
    m_clrPalette(14) = RGB(180, 83, 9)
    m_clrPalette(15) = RGB(185, 28, 28)
    m_clrPalette(16) = RGB(109, 40, 217)
    m_clrPalette(17) = RGB(15, 118, 110)
    ' Row 4: Neutrals & soft highlights
    m_clrPalette(18) = RGB(30, 41, 59)
    m_clrPalette(19) = RGB(100, 116, 139)
    m_clrPalette(20) = RGB(148, 163, 184)
    m_clrPalette(21) = RGB(203, 213, 225)
    m_clrPalette(22) = RGB(254, 240, 138)
    m_clrPalette(23) = RGB(255, 255, 255)
End Sub

Private Sub EnsureColorPickerChrome()
    If m_clrPickBuilt Or m_hostFrame Is Nothing Then Exit Sub
    InitColorPaletteTable
    '
    Set m_clrPickFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "ClrPick", False)
    With m_clrPickFrame
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(148, 163, 184)
        .SpecialEffect = fmSpecialEffectFlat
        .ScrollBars = fmScrollBarsNone
        .BackColor = m_backColor
        .TabStop = False
    End With
    '
    Dim padX As Single: padX = SnapX(6!)
    Dim padY As Single: padY = SnapY(6!)
    ' 18 pt maps to exact integer square pixels at every standard DPI (24/30/36/42/48 px)
    Dim swW As Single: swW = SnapX(18!)
    Dim swH As Single: swH = SnapY(18!)
    Dim gapX As Single: gapX = SnapX(3.75!)
    Dim gapY As Single: gapY = SnapY(3.75!)
    '
    Dim i As Long, r As Long, c As Long
    For i = 0 To CLR_PICK_COUNT - 1
        r = i \ 6
        c = i Mod 6
        Set m_clrSwatches(i) = m_clrPickFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ClrSw_" & i, True)
        With m_clrSwatches(i)
            .BackStyle = fmBackStyleOpaque
            .BackColor = m_clrPalette(i)
            .BorderStyle = fmBorderStyleSingle
            .BorderColor = RGB(203, 213, 225)
            .Caption = vbNullString
            .Move SnapX(padX + CSng(c) * (swW + gapX)), SnapY(padY + CSng(r) * (swH + gapY)), swW, swH
        End With
    Next i
    '
    Set m_clrHoverBox = m_clrPickFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ClrHov", False)
    InitHollowBox m_clrHoverBox, m_selectionColor
    '
    Dim barTop As Single: barTop = SnapY(padY + 4! * swH + 3! * gapY + 5.25!)
    Dim barH As Single: barH = SnapY(18!)
    Dim prevW As Single: prevW = SnapX(18!)
    Set m_clrPreviewBox = m_clrPickFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ClrPrev", True)
    With m_clrPreviewBox
        .BackStyle = fmBackStyleOpaque
        .BackColor = m_clrPalette(0)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(148, 163, 184)
        .Caption = vbNullString
        .Move padX, barTop, prevW, barH
    End With
    '
    Dim hexLeft As Single: hexLeft = SnapX(padX + prevW + gapX)
    Dim hexW As Single: hexW = SnapX(63.75!)
    Set m_clrHexBox = m_clrPickFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "ClrHex", True)
    With m_clrHexBox
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = m_selectionColor
        .SpecialEffect = fmSpecialEffectFlat
        .SelectionMargin = False
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .ForeColor = m_foreColor
        .TabStop = False
        SyncToolbarTextBoxFont m_clrHexBox
        .Move hexLeft, barTop, hexW, barH
    End With
    '
    Dim btnLeft As Single: btnLeft = SnapX(hexLeft + hexW + gapX)
    Dim btnW As Single: btnW = SnapX(37.5!)
    Set m_clrApplyBg = m_clrPickFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ClrAppBg", True)
    With m_clrApplyBg
        .BackStyle = fmBackStyleOpaque
        .BackColor = m_selectionColor
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = m_selectionColor
        .Caption = vbNullString
        .Move btnLeft, barTop, btnW, barH
    End With
    Set m_clrApplyTxt = m_clrPickFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ClrAppTxt", True)
    With m_clrApplyTxt
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .ForeColor = RGB(255, 255, 255)
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .Caption = "Apply"
        SyncToolbarFont m_clrApplyTxt
        SetFontBoldSafe .Font, True
        .Move btnLeft, SnapY(barTop + 3!), btnW, 18!
    End With
    '
    Set m_clrPickOverlay = CreateHitOverlay(m_clrPickFrame, m_ctlPrefix & "ClrHit")
    Dim popW As Single: popW = SnapX(btnLeft + btnW + padX + 1.5!)
    Dim popH As Single: popH = SnapY(barTop + barH + padY + 1.5!)
    m_clrPickFrame.Width = popW
    m_clrPickFrame.Height = popH
    m_clrPickOverlay.Move 0!, 0!, MaxSng(40!, m_clrPickFrame.InsideWidth), MaxSng(40!, m_clrPickFrame.InsideHeight)
    m_clrPickOverlay.ZOrder 0
    m_clrHexBox.ZOrder 0
    m_clrPickBuilt = True
End Sub

Private Function ExtractCellCurrentColor(ByVal srcRow As Long, ByVal colIdx As Long) As Long
    If srcRow >= 0 And srcRow < m_totalRows And colIdx >= 0 And colIdx < m_colCount Then
        If m_cellStyleCount > 0 Then
            If m_rowStyles(srcRow).HasCellOverrides Then
                Dim ovIdx As Long: ovIdx = FindCellStyleIndex(srcRow, colIdx)
                If ovIdx >= 0 Then
                    If m_cellStyles(ovIdx).Style.HasSwatchColor Then
                        ExtractCellCurrentColor = ResolveNativeColor(m_cellStyles(ovIdx).Style.SwatchColor)
                        Exit Function
                    End If
                End If
            End If
        End If
        Dim rv As Variant: rv = m_data(colIdx, srcRow)
        If m_cols(colIdx).ColType = lbColColorSwatch Then
            Dim swLong As Long
            If Not IsEmpty(rv) And Not IsNull(rv) And Not IsError(rv) Then
                If TryParseValidColorLong(CStr(rv), swLong) Then
                    ExtractCellCurrentColor = ResolveNativeColor(swLong)
                    Exit Function
                End If
            End If
        ElseIf m_cols(colIdx).ColType = lbColColorBadge Then
            Dim bCol As Long, bTxt As String, hasSw As Boolean
            ParseBadgeValue rv, False, 0, bCol, bTxt, hasSw
            If hasSw Then
                ExtractCellCurrentColor = ResolveNativeColor(bCol)
                Exit Function
            End If
        End If
    End If
    ExtractCellCurrentColor = RGB(59, 130, 246)
End Function

Private Function TryParseValidColorLong(ByRef sRaw As String, ByRef outClr As Long) As Boolean
    Dim s As String: s = Trim$(sRaw)
    If LenB(s) = 0 Then Exit Function
    Dim checkS As String: checkS = s
    If Left$(checkS, 1) = "-" Or Left$(checkS, 1) = "+" Then checkS = Mid$(checkS, 2)
    If LenB(checkS) = 0 Or Len(checkS) > 11 Then Exit Function
    Dim k As Long, ch As Integer
    For k = 1 To Len(checkS)
        ch = AscW(Mid$(checkS, k, 1))
        If ch < 48 Or ch > 57 Then Exit Function
    Next k
    Dim d As Double: d = Val(s)
    If d < -2147483648# Or d > 2147483647# Then Exit Function
    outClr = CLng(d)
    TryParseValidColorLong = True
End Function

Private Function ColorToHexString(ByVal nativeRGB As Long) As String
    Dim c As Long: c = ResolveNativeColor(nativeRGB)
    Dim r As Long: r = c And &HFF&
    Dim g As Long: g = (c \ &H100&) And &HFF&
    Dim b As Long: b = (c \ &H10000) And &HFF&
    ColorToHexString = "#" & Right$("0" & Hex$(r), 2) & Right$("0" & Hex$(g), 2) & Right$("0" & Hex$(b), 2)
End Function

Private Function TryParseColorInput(ByVal rawInput As String, ByRef outColor As Long) As Boolean
    Dim s As String: s = Trim$(rawInput)
    If LenB(s) = 0 Then Exit Function
    '
    ' Support comma-separated R, G, B (e.g. "59, 130, 246")
    If InStr(1, s, ",", vbBinaryCompare) > 0 Then
        Dim parts() As String: parts = Split(s, ",")
        If UBound(parts) = 2 Then
            Dim p0 As String: p0 = Trim$(parts(0))
            Dim p1 As String: p1 = Trim$(parts(1))
            Dim p2 As String: p2 = Trim$(parts(2))
            If IsNumeric(p0) And IsNumeric(p1) And IsNumeric(p2) Then
                Dim d0 As Double: d0 = Val(Replace(p0, ",", "."))
                Dim d1 As Double: d1 = Val(Replace(p1, ",", "."))
                Dim d2 As Double: d2 = Val(Replace(p2, ",", "."))
                If d0 < 0# Then d0 = 0#
                If d0 > 255# Then d0 = 255#
                If d1 < 0# Then d1 = 0#
                If d1 > 255# Then d1 = 255#
                If d2 < 0# Then d2 = 0#
                If d2 > 255# Then d2 = 255#
                outColor = RGB(CLng(Round(d0, 0)), CLng(Round(d1, 0)), CLng(Round(d2, 0)))
                TryParseColorInput = True
            End If
        End If
        Exit Function
    End If
    '
    ' Support #RRGGBB, RRGGBB, or #RGB
    If Left$(s, 1) = "#" Then s = Mid$(s, 2)
    If Len(s) = 3 Then
        s = Mid$(s, 1, 1) & Mid$(s, 1, 1) & Mid$(s, 2, 1) & Mid$(s, 2, 1) & Mid$(s, 3, 1) & Mid$(s, 3, 1)
    End If
    If Len(s) <> 6 Then Exit Function
    Dim k As Long, ch As Integer
    For k = 1 To 6
        ch = AscW(Mid$(s, k, 1))
        If Not ((ch >= 48 And ch <= 57) Or (ch >= 65 And ch <= 70) Or (ch >= 97 And ch <= 102)) Then
            Exit Function
        End If
    Next k
    Dim rH As Long: rH = CLng("&H" & Mid$(s, 1, 2))
    Dim gH As Long: gH = CLng("&H" & Mid$(s, 3, 2))
    Dim bH As Long: bH = CLng("&H" & Mid$(s, 5, 2))
    outColor = RGB(rH, gH, bH)
    TryParseColorInput = True
End Function

Private Sub OpenColorPickerForCell(ByVal vRow As Long, ByVal colIdx As Long, ByVal prefHostX As Single, ByVal prefHostY As Single)
    If Not m_isInitialized Or m_locked Or vRow < 0 Or vRow >= m_viewCount Then Exit Sub
    If colIdx < 0 Or colIdx >= m_colCount Then Exit Sub
    '
    ' If right-clicked on a non-color column inside a multi-col selection, resolve to first editable color column in span
    If Not (m_cols(colIdx).Visible And m_cols(colIdx).Editable _
        And (m_cols(colIdx).ColType = lbColColorBadge Or m_cols(colIdx).ColType = lbColColorSwatch)) Then
        If Me.HasCellSelection Then
            Dim scanC As Long, foundC As Long: foundC = -1
            For scanC = m_selCol1 To m_selCol2
                If IsVisibleCol(scanC) And m_cols(scanC).Editable Then
                    If m_cols(scanC).ColType = lbColColorBadge Or m_cols(scanC).ColType = lbColColorSwatch Then
                        foundC = scanC
                        Exit For
                    End If
                End If
            Next scanC
            If foundC < 0 Then Exit Sub
            colIdx = foundC
        Else
            Exit Sub
        End If
    End If
    '
    If m_inputState.Active Then CancelActiveInput True
    CloseAllPopups
    SetSearchFocused False
    EnsureColorPickerChrome
    m_clrPickFrame.BackColor = m_backColor
    m_clrHexBox.ForeColor = m_foreColor
    '
    m_clrPickViewRow = vRow
    m_clrPickCol = colIdx
    m_clrHoverIdx = -1
    m_clrHoverApply = False
    m_clrHoverBox.Visible = False
    PaintColorApplyBtn
    '
    Dim curColRGB As Long: curColRGB = ExtractCellCurrentColor(m_viewMap(vRow), colIdx)
    m_clrPreviewBox.BackColor = curColRGB
    m_suppressClrHex = True
    m_clrHexBox.Value = ColorToHexString(curColRGB)
    m_clrHexBox.BorderColor = m_selectionColor
    m_suppressClrHex = False
    '
    ' Highlight matching palette swatch if present
    Dim i As Long
    For i = 0 To CLR_PICK_COUNT - 1
        If m_clrPalette(i) = curColRGB Then
            SetColorSwatchHover i
            Exit For
        End If
    Next i
    '
    Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
    Dim hostInH As Single: hostInH = m_hostFrame.InsideHeight
    Dim popW As Single: popW = m_clrPickFrame.Width
    Dim popH As Single: popH = m_clrPickFrame.Height
    '
    Dim anchorX As Single, anchorBotY As Single, anchorTopY As Single
    If prefHostX >= 0! And prefHostY >= 0! Then
        anchorX = prefHostX
        anchorBotY = prefHostY
        anchorTopY = prefHostY
    Else
        EnsureVisible vRow, colIdx
        If m_cols(colIdx).IsFrozen Then
            anchorX = m_frozenBodyFrame.Left + m_cols(colIdx).Left
        Else
            anchorX = m_bodyFrame.Left + m_cols(colIdx).Left - m_bodyFrame.ScrollLeft
        End If
        Dim rTop As Single: rTop = RowTopInViewport(vRow, MaxLng(0, m_topViewRow), SnapY(m_bodyFrame.ScrollTop))
        anchorTopY = m_bodyFrame.Top + (rTop - m_bodyFrame.ScrollTop)
        anchorBotY = anchorTopY + m_rowHeight
    End If
    '
    Dim posLeft As Single: posLeft = SnapX(ClampSng(anchorX, 1.5!, MaxSng(1.5!, hostInW - popW - 1.5!)))
    Dim posTop As Single
    If anchorBotY + popH <= hostInH - 1.5! Then
        posTop = SnapY(MaxSng(1.5!, anchorBotY))
    ElseIf anchorTopY - popH >= 1.5! Then
        posTop = SnapY(anchorTopY - popH)
    Else
        posTop = SnapY(ClampSng(anchorBotY, 1.5!, MaxSng(1.5!, hostInH - popH - 1.5!)))
    End If
    '
    m_clrPickFrame.Move posLeft, posTop, popW, popH
    m_clrPickOpen = True
    m_clrPickFrame.Visible = True
    m_clrPickFrame.ZOrder 0
    m_clrPickOverlay.ZOrder 0
    m_clrHexBox.ZOrder 0
    On Error Resume Next
    m_hostFrame.SetFocus
    m_clrPickFrame.SetFocus
    m_clrHexBox.SelStart = 0
    m_clrHexBox.SelLength = Len(m_clrHexBox.Value)
    m_clrHexBox.SetFocus
    On Error GoTo 0
End Sub

Private Sub CloseColorPicker()
    If Not m_clrPickOpen Then Exit Sub
    m_clrPickOpen = False
    m_clrHoverIdx = -1
    m_clrHoverApply = False
    If Not m_clrHoverBox Is Nothing Then m_clrHoverBox.Visible = False
    If Not m_clrPickFrame Is Nothing Then m_clrPickFrame.Visible = False
End Sub

Private Sub SetColorSwatchHover(ByVal swIdx As Long)
    m_clrHoverIdx = swIdx
    If Not m_clrPickBuilt Or m_clrHoverBox Is Nothing Then Exit Sub
    If swIdx < 0 Or swIdx >= CLR_PICK_COUNT Then
        If m_clrHoverBox.Visible Then m_clrHoverBox.Visible = False
    Else
        With m_clrSwatches(swIdx)
            MoveControlIfNeeded m_clrHoverBox, SnapX(.Left - 1.5!), SnapY(.Top - 1.5!), SnapX(.Width + 3!), SnapY(.Height + 3!)
        End With
        m_clrHoverBox.BorderColor = m_selectionColor
        If Not m_clrHoverBox.Visible Then m_clrHoverBox.Visible = True
        m_clrHoverBox.ZOrder 0
        m_clrPickOverlay.ZOrder 0
        m_clrHexBox.ZOrder 0
    End If
End Sub

Private Sub PaintColorApplyBtn()
    If Not m_clrPickBuilt Or m_clrApplyBg Is Nothing Then Exit Sub
    Dim bg As Long: bg = IIf(m_clrHoverApply, RGB(29, 78, 216), m_selectionColor)
    If m_clrApplyBg.BackColor <> bg Then m_clrApplyBg.BackColor = bg
    If m_clrApplyBg.BorderColor <> bg Then m_clrApplyBg.BorderColor = bg
End Sub

Private Function HitTestColorSwatch(ByVal X As Single, ByVal Y As Single) As Long
    Dim i As Long
    For i = 0 To CLR_PICK_COUNT - 1
        If PointInLabel(m_clrSwatches(i), X, Y) Then
            HitTestColorSwatch = i
            Exit Function
        End If
    Next i
    HitTestColorSwatch = -1
End Function

Private Sub m_clrPickOverlay_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_clrPickOpen Then Exit Sub
    Dim hitSw As Long: hitSw = HitTestColorSwatch(X, Y)
    If hitSw <> m_clrHoverIdx Then SetColorSwatchHover hitSw
    Dim hitBtn As Boolean: hitBtn = PointInLabel(m_clrApplyBg, X, Y)
    If hitBtn <> m_clrHoverApply Then
        m_clrHoverApply = hitBtn
        PaintColorApplyBtn
    End If
End Sub

Private Sub m_clrPickOverlay_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_clrPickOpen Then Exit Sub
    If Button <> 1 Then
        CloseColorPicker
        Me.SetFocus
        Exit Sub
    End If
    Dim hitSw As Long: hitSw = HitTestColorSwatch(X, Y)
    If hitSw >= 0 And hitSw < CLR_PICK_COUNT Then
        Dim chosen As Long: chosen = m_clrPalette(hitSw)
        CloseColorPicker
        ApplyPickedColorToSelection chosen
        Me.SetFocus
        Exit Sub
    End If
    If PointInLabel(m_clrApplyBg, X, Y) Then
        CommitCustomHexColor
    End If
End Sub

Private Sub m_clrHexBox_Change()
    If m_suppressClrHex Or Not m_clrPickOpen Then Exit Sub
    Dim parsed As Long
    If TryParseColorInput(m_clrHexBox.Value, parsed) Then
        m_clrPreviewBox.BackColor = parsed
        m_clrHexBox.BorderColor = m_selectionColor
    End If
End Sub

Private Sub m_clrHexBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not m_clrPickOpen Then Exit Sub
    Select Case KeyCode.Value
        Case vbKeyReturn
            CommitCustomHexColor
            KeyCode.Value = 0
        Case vbKeyEscape
            CloseColorPicker
            Me.SetFocus
            KeyCode.Value = 0
    End Select
End Sub

Private Sub CommitCustomHexColor()
    If Not m_clrPickOpen Or m_clrHexBox Is Nothing Then Exit Sub
    Dim parsed As Long
    If Not TryParseColorInput(m_clrHexBox.Value, parsed) Then
        m_clrHexBox.BorderColor = RGB(220, 38, 38)
        Beep
        Exit Sub
    End If
    CloseColorPicker
    ApplyPickedColorToSelection parsed
    Me.SetFocus
End Sub

Private Sub ApplyPickedColorToSelection(ByVal pickedColor As Long)
    If m_locked Or m_viewCount <= 0 Then Exit Sub
    Dim prevBoundClr As Variant
    If m_updateDepth = 0 Then prevBoundClr = Me.Value
    Dim cleanRGB As Long: cleanRGB = ResolveNativeColor(pickedColor)
    Dim ancVRow As Long: ancVRow = IIf(m_clrPickViewRow >= 0 And m_clrPickViewRow < m_viewCount, m_clrPickViewRow, MaxLng(0, m_activeViewRow))
    Dim ancSrc As Long: ancSrc = m_viewMap(ancVRow)
    Dim ancCol As Long: ancCol = IIf(m_clrPickCol >= 0 And m_clrPickCol < m_colCount, m_clrPickCol, MaxLng(0, m_activeCol))
    '
    BeginUndoBatch ancSrc, ancCol
    Dim v As Long, c As Long, srcR As Long
    Dim changedCnt As Long, needsRebuild As Boolean
    '
    If Me.HasCellSelection Then
        For v = m_selRow1 To m_selRow2
            srcR = m_viewMap(v)
            For c = m_selCol1 To m_selCol2
                If ApplySingleCellColorEdit(srcR, c, cleanRGB) Then
                    changedCnt = changedCnt + 1
                    If NeedsProjectionRebuildForCol(c) Then needsRebuild = True
                End If
            Next c
        Next v
    ElseIf Me.SelectionCount > 0 And IsVisibleCol(ancCol) And m_cols(ancCol).Editable Then
        For v = 0 To m_viewCount - 1
            srcR = m_viewMap(v)
            If m_selected(srcR) Then
                If ApplySingleCellColorEdit(srcR, ancCol, cleanRGB) Then
                    changedCnt = changedCnt + 1
                    If NeedsProjectionRebuildForCol(ancCol) Then needsRebuild = True
                End If
            End If
        Next v
    Else
        If ApplySingleCellColorEdit(ancSrc, ancCol, cleanRGB) Then
            changedCnt = changedCnt + 1
            If NeedsProjectionRebuildForCol(ancCol) Then needsRebuild = True
        End If
    End If
    '
    CommitUndoBatch
    If changedCnt > 0 Then
        Dim prevV As Long: prevV = m_viewCount
        m_anchorBgValid = False
        InvalidatePoolBindings
        RequestRefresh DataChanged:=needsRebuild, LayoutChanged:=needsRebuild
        If needsRebuild Then
            If m_updateDepth = 0 Then
                RestoreActiveSourceRow ancSrc
                If m_viewCount <> prevV Then RaiseEvent FilterChanged(m_viewCount, m_totalRows)
            Else
                m_dirtyFilterEvent = True
            End If
        End If
        If m_updateDepth = 0 Then
            If Not VariantsEqual(prevBoundClr, Me.Value) Then RaiseEvent Change
        End If
    End If
End Sub

Private Function ApplySingleCellColorEdit(ByVal srcRow As Long, ByVal colIdx As Long, ByVal cleanRGB As Long) As Boolean
    If Not IsVisibleCol(colIdx) Or Not m_cols(colIdx).Editable Then Exit Function
    Dim cType As lbColumnType: cType = m_cols(colIdx).ColType
    If cType <> lbColColorSwatch And cType <> lbColColorBadge Then Exit Function
    '
    Dim oldVal As Variant: oldVal = m_data(colIdx, srcRow)
    Dim newVal As Variant
    If cType = lbColColorSwatch Then
        newVal = cleanRGB
    Else
        Dim dummyC As Long, dummyH As Boolean, bTxt As String
        ParseBadgeValue oldVal, False, 0, dummyC, bTxt, dummyH
        newVal = CStr(cleanRGB) & "|" & bTxt
    End If
    '
    Dim hadStyleOvr As Boolean, oldStyleSw As Long, ovIdx As Long: ovIdx = -1
    If m_cellStyleCount > 0 Then
        If m_rowStyles(srcRow).HasCellOverrides Then
            ovIdx = FindCellStyleIndex(srcRow, colIdx)
            If ovIdx >= 0 Then
                hadStyleOvr = m_cellStyles(ovIdx).Style.HasSwatchColor
                oldStyleSw = m_cellStyles(ovIdx).Style.SwatchColor
            End If
        End If
    End If
    If VariantsEqual(oldVal, newVal) And Not (hadStyleOvr And ResolveNativeColor(oldStyleSw) <> cleanRGB) Then Exit Function
    '
    Dim cancelCell As Boolean
    RaiseEvent CellValueChanged(srcRow, colIdx, oldVal, newVal, cancelCell)
    If cancelCell Then Exit Function
    If VariantsEqual(oldVal, newVal) And Not hadStyleOvr Then Exit Function
    '
    RecordUndoCell srcRow, colIdx, oldVal, newVal, hadStyleOvr, oldStyleSw
    m_data(colIdx, srcRow) = newVal
    If hadStyleOvr And ovIdx >= 0 Then m_cellStyles(ovIdx).Style.HasSwatchColor = False
    InvalidateCellDisplayAndSearch srcRow, colIdx
    ApplySingleCellColorEdit = True
End Function

#If Mac Then
#Else
Private Sub m_font_FontChanged(ByVal PropertyName As String)
    If m_suppressFontEvent Then Exit Sub
    m_fontName = m_font.Name
    m_fontSize = CSng(m_font.Size)
    m_fontBold = m_font.Bold
    m_fontItalic = m_font.Italic
    m_fontUnderline = m_font.Underline
    m_fontStrikethrough = m_font.Strikethrough
    ApplyFontChange
End Sub
#End If

'===============================================================================
' Internal Helpers: Hit-Testing, Measurement, Formatting, Storage & Math
'===============================================================================
Private Function HitTestViewRow(ByVal viewportY As Single) As Long
    If viewportY < 0! Or m_viewCount = 0 Then
        HitTestViewRow = -1
        Exit Function
    End If
    Dim r As Long
    If Not m_scaledScrollMode Then
        r = Int((m_bodyFrame.ScrollTop + viewportY) / m_rowHeight)
    Else
        r = m_topViewRow + Int(viewportY / m_rowHeight)
    End If
    If r < 0 Or r >= m_viewCount Then HitTestViewRow = -1 Else HitTestViewRow = r
End Function

Private Function HitTestColumn(ByVal inFrozenPane As Boolean, ByVal paneX As Single) As Long
    Dim c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).IsFrozen = inFrozenPane Then
            If paneX >= m_cols(c).Left And paneX < m_cols(c).Left + m_cols(c).Width Then
                HitTestColumn = c
                Exit Function
            End If
        End If
    Next c
    HitTestColumn = -1
End Function

Private Function FirstVisibleColumn() As Long
    Dim c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            FirstVisibleColumn = c
            Exit Function
        End If
    Next c
    FirstVisibleColumn = -1
End Function

Private Function LastVisibleColumn() As Long
    Dim c As Long
    For c = m_colCount - 1 To 0 Step -1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            LastVisibleColumn = c
            Exit Function
        End If
    Next c
    LastVisibleColumn = -1
End Function

Private Function HitTestDragViewRow(ByVal viewportY As Single) As Long
    If m_viewCount <= 0 Then
        HitTestDragViewRow = -1
        Exit Function
    End If
    Dim bodyInH As Single: bodyInH = m_bodyFrame.InsideHeight
    Dim r As Long
    If viewportY < 0! Then
        If Not m_scaledScrollMode Then
            r = Int((m_bodyFrame.ScrollTop - m_pxToPtY) / m_rowHeight)
        Else
            r = m_topViewRow - 1
        End If
    ElseIf viewportY >= bodyInH Then
        If Not m_scaledScrollMode Then
            r = Int((m_bodyFrame.ScrollTop + bodyInH + m_pxToPtY) / m_rowHeight)
        Else
            r = m_topViewRow + MaxLng(1, FullVisibleRows())
        End If
    ElseIf Not m_scaledScrollMode Then
        r = Int((m_bodyFrame.ScrollTop + viewportY) / m_rowHeight)
    Else
        r = m_topViewRow + Int(viewportY / m_rowHeight)
    End If
    HitTestDragViewRow = ClampLng(r, 0, m_viewCount - 1)
End Function

Private Function HitTestDragColumn(ByVal startedInFrozen As Boolean, ByVal rawOverlayX As Single) As Long
    Dim freezeSplitW As Single: freezeSplitW = IIf(HasFrozenDataColumns(), SnapX(1.5!), 0!)
    Dim gutW As Single: gutW = GutterWidthPt()
    Dim hostBodyX As Single
    If startedInFrozen Then
        hostBodyX = rawOverlayX
    Else
        hostBodyX = m_frozenWidthPt + freezeSplitW + rawOverlayX
    End If
    Dim scrLocalX As Single: scrLocalX = hostBodyX - m_frozenWidthPt - freezeSplitW
    '
    ' When dragging left from the scrollable pane while ScrollLeft > 0, auto-scroll
    ' scrollable columns back to 0 first before crossing into frozen columns!
    If Not (Not startedInFrozen And m_bodyFrame.ScrollLeft > 0.05! And scrLocalX < 0!) Then
        If hostBodyX < gutW Then
            HitTestDragColumn = FirstVisibleColumn()
            Exit Function
        End If
        If HasFrozenDataColumns() And hostBodyX < m_frozenWidthPt Then
            Dim fCol As Long: fCol = HitTestColumn(True, hostBodyX)
            If fCol >= 0 Then
                HitTestDragColumn = fCol
                Exit Function
            End If
        End If
    End If
    '
    Dim bodyInW As Single: bodyInW = m_bodyFrame.InsideWidth
    Dim scrPaneX As Single
    If scrLocalX < 0! Then
        scrPaneX = MaxSng(0!, m_bodyFrame.ScrollLeft - m_pxToPtX * 4!)
    ElseIf scrLocalX > bodyInW Then
        scrPaneX = m_bodyFrame.ScrollLeft + bodyInW + m_pxToPtX * 4!
    Else
        scrPaneX = m_bodyFrame.ScrollLeft + scrLocalX
    End If
    '
    Dim c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And Not m_cols(c).IsFrozen Then
            If scrPaneX >= m_cols(c).Left And scrPaneX < m_cols(c).Left + m_cols(c).Width Then
                HitTestDragColumn = c
                Exit Function
            End If
        End If
    Next c
    '
    If scrPaneX >= m_scrollColsWidthPt Then
        HitTestDragColumn = LastVisibleColumn()
    Else
        HitTestDragColumn = FirstVisibleColumn()
    End If
End Function

Private Function HitTestColumnDivider(ByVal inFrozenPane As Boolean, ByVal paneX As Single) As Long
    Dim c As Long, rightEdge As Single
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).IsFrozen = inFrozenPane Then
            rightEdge = m_cols(c).Left + m_cols(c).Width
            If Abs(paneX - rightEdge) <= RESIZE_GRIP_PT Then
                HitTestColumnDivider = c
                Exit Function
            End If
        End If
    Next c
    HitTestColumnDivider = -1
End Function

Private Sub EnsureMeasureLabel()
    If m_measureLabel Is Nothing Then
        Set m_measureLabel = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "MeasureLbl", False)
        With m_measureLabel
            .AutoSize = True
            .WordWrap = False
            .Left = -500!
            .Top = -500!
        End With
    End If
    SyncLabelFont m_measureLabel
End Sub

Private Sub RecalcRowHeightFromFont()
    If Not m_isInitialized Then Exit Sub
    EnsureMeasureLabel
    SetFontBoldSafe m_measureLabel.Font, True
    m_measureLabel.Caption = "Wg" & Chr$(193) & "y09"
    m_measuredTextHeight = SnapY(m_measureLabel.Height)
    SetFontBoldSafe m_measureLabel.Font, m_fontBold
    '
    If m_autoRowHeight Then
        m_rowHeight = SnapY(m_measuredTextHeight + m_padTop + m_padBottom + m_linePtY)
        If m_rowHeight < SnapY(15!) Then m_rowHeight = SnapY(15!)
    End If
    m_toolbarHeight = SnapY(MaxSng(27.75!, m_measuredTextHeight + 14.25!))
    m_headerHeight = SnapY(MaxSng(m_headerHeight, m_measuredTextHeight + 6!))
    m_summaryHeight = SnapY(MaxSng(18.75!, m_measuredTextHeight + 6!))
    m_footerHeight = SnapY(MaxSng(16.5!, m_measuredTextHeight + 4.5!))
End Sub

Private Sub ApplyFontChange()
    If Not m_isInitialized Then Exit Sub
    SyncFrameDefaultFont m_frozenBodyFrame
    SyncFrameDefaultFont m_bodyFrame
    RecalcRowHeightFromFont
    SyncToolbarFont m_footerLabel
    SyncToolbarFont m_footerRightLabel
    SyncToolbarFont m_searchIcon
    SyncClearIconFont m_searchClearLbl
    SyncTextBoxFont m_searchBox
    SyncToolbarFont m_cornerGlyph
    Dim p As Long
    For p = 0 To TOOL_PILL_COUNT - 1
        SyncToolbarFont m_toolPillTxt(p)
    Next p
    SyncLabelFont m_emptyLabel
    SyncTextBoxFont m_inputBox
    '
    Dim c As Long, s As Long
    For c = 0 To m_headerColCap - 1
        If Not m_headerLabels(c) Is Nothing Then
            SyncLabelFont m_headerLabels(c)
            SetFontBoldSafe m_headerLabels(c).Font, True
            SyncSortArrowFont m_headerSortLabels(c)
            SyncHeaderFilterBtnFont m_filterDropBtns(c)
        End If
    Next c
    If m_summaryBuilt Then
        For c = 0 To m_summaryColCap - 1
            If Not m_summaryLabels(c) Is Nothing Then
                SyncLabelFont m_summaryLabels(c)
                SetFontBoldSafe m_summaryLabels(c).Font, True
            End If
        Next c
    End If
    If m_ctxMenuBuilt Then
        For c = 0 To CTX_MENU_MAX_ITEMS - 1
            If Not m_ctxItemLbls(c) Is Nothing Then SyncToolbarFont m_ctxItemLbls(c)
            If Not m_ctxShortLbls(c) Is Nothing Then SyncToolbarFont m_ctxShortLbls(c)
        Next c
    End If
    If m_clrPickBuilt Then
        SyncToolbarTextBoxFont m_clrHexBox
        SyncToolbarFont m_clrApplyTxt
        SetFontBoldSafe m_clrApplyTxt.Font, True
    End If
    SyncFilterDropdownFonts
    For s = 0 To m_poolCount - 1
        For c = 0 To m_pool(s).CellCapCount - 1
            If Not m_pool(s).Cells(c) Is Nothing Then
                If c >= m_colCount Then
                    SyncLabelFont m_pool(s).Cells(c)
                ElseIf m_cols(c).ColType <> lbColCheckBox Then
                    SyncLabelFont m_pool(s).Cells(c)
                End If
            End If
        Next c
    Next s
    InvalidatePoolCellCaches
    '
    RequestRefresh DataChanged:=False, LayoutChanged:=True
End Sub

' Safe Font sync in 64-bit MSForms (avoids FM20 NewFont VT_BOOL stack-VARIANT bug!)
Private Sub SyncFrameDefaultFont(ByVal fr As MSForms.Frame)
    If fr Is Nothing Then Exit Sub
    With fr.Font
        If .Name <> m_fontName Then .Name = m_fontName
        If Abs(.Size - m_fontSize) > 0.05! Then .Size = m_fontSize
    End With
End Sub

Private Sub SyncLabelFont(ByVal lbl As MSForms.Label)
    If lbl Is Nothing Then Exit Sub
    With lbl.Font
        If .Name <> m_fontName Then .Name = m_fontName
        If Abs(.Size - m_fontSize) > 0.05! Then .Size = m_fontSize
    End With
    ApplyFontFlagsSafe lbl.Font, m_fontBold, m_fontItalic, m_fontUnderline, m_fontStrikethrough
End Sub

Private Sub SyncToolbarFont(ByVal lbl As MSForms.Label)
    If lbl Is Nothing Then Exit Sub
    With lbl.Font
        If .Name <> m_fontName Then .Name = m_fontName
        If Abs(.Size - 8.25!) > 0.05! Then .Size = 8.25!
    End With
    ApplyFontFlagsSafe lbl.Font, False, False, False, False
End Sub

Private Sub SyncClearIconFont(ByVal lbl As MSForms.Label)
    If lbl Is Nothing Then Exit Sub
    With lbl.Font
        If .Name <> m_fontName Then .Name = m_fontName
        If Abs(.Size - 6.5!) > 0.05! Then .Size = 6.5!
    End With
    ApplyFontFlagsSafe lbl.Font, False, False, False, False
End Sub

Private Sub SyncHeaderFilterBtnFont(ByVal lbl As MSForms.Label)
    If lbl Is Nothing Then Exit Sub
    With lbl.Font
        If .Name <> m_fontName Then .Name = m_fontName
        If Abs(.Size - 5.5!) > 0.05! Then .Size = 5.5!
    End With
    ApplyFontFlagsSafe lbl.Font, False, False, False, False
End Sub

Private Sub SyncSortArrowFont(ByVal lbl As MSForms.Label)
    If lbl Is Nothing Then Exit Sub
    Dim arrowSz As Single: arrowSz = MaxSng(5.5!, m_fontSize - 3!)
    With lbl.Font
        If .Name <> m_fontName Then .Name = m_fontName
        If Abs(.Size - arrowSz) > 0.05! Then .Size = arrowSz
    End With
    ApplyFontFlagsSafe lbl.Font, False, False, False, False
End Sub

Private Sub SyncTextBoxFont(ByVal tb As MSForms.TextBox)
    If tb Is Nothing Then Exit Sub
    With tb.Font
        If .Name <> m_fontName Then .Name = m_fontName
        If Abs(.Size - m_fontSize) > 0.05! Then .Size = m_fontSize
    End With
    ApplyFontFlagsSafe tb.Font, False, False, False, False
End Sub

' Measures top candidate strings via AutoSize label (fast O(N) length scan + O(1) COM calls!)
Private Function MeasureBestColumnWidth(ByVal Col As Long _
                                      , ByVal IncludeHeader As Boolean _
                                      , ByVal MaxWidth As Single) As Single
    Dim maxW As Single: maxW = MIN_COL_WIDTH_PT
    EnsureMeasureLabel
    '
    If m_cols(Col).ColType = lbColColorSwatch Then
        maxW = SnapX(36!)
    ElseIf m_cols(Col).ColType = lbColCheckBox Then
        maxW = SnapX(30!)
    End If
    '
    If IncludeHeader And m_showHeaders And LenB(m_cols(Col).Header) > 0 Then
        SetFontBoldSafe m_measureLabel.Font, True
        m_measureLabel.Caption = m_cols(Col).Header
        Dim fltExtraW As Single
        fltExtraW = IIf(m_showFilters And m_cols(Col).ColType <> lbColColorSwatch, 16.5!, 0!)
        Dim hdrW As Single
        hdrW = m_measureLabel.Width + m_padLeft + m_padRight + IIf(m_cols(Col).Sortable, 12!, 3!) + fltExtraW + m_linePtX
        If hdrW > maxW Then maxW = hdrW
    End If
    '
    If m_cols(Col).ColType <> lbColColorSwatch And m_cols(Col).ColType <> lbColCheckBox And m_viewCount > 0 Then
        ' Collect up to 6 longest distinct formatted strings across visible rows
        Const TOP_K As Long = 6
        Dim bestStrs(0 To TOP_K - 1) As String
        Dim bestLens(0 To TOP_K - 1) As Long
        Dim v As Long, sText As String, sLen As Long, slot As Long, shiftIdx As Long
        '
        Dim plainStringCol As Boolean
        plainStringCol = (m_cols(Col).ColType = lbColText And LenB(m_cols(Col).NumberFormat) = 0)
        Dim srcRow As Long, rawCell As Variant
        For v = 0 To m_viewCount - 1
            srcRow = m_viewMap(v)
            If plainStringCol Then
                rawCell = m_data(Col, srcRow)
                If VarType(rawCell) = vbString Then
                    sLen = Len(rawCell)
                    If sLen <= bestLens(TOP_K - 1) Then GoTo NextAutoFitRow
                    sText = rawCell
                Else
                    sText = GetCachedCellDisplay(srcRow, Col)
                    sLen = Len(sText)
                End If
            Else
                sText = GetCachedCellDisplay(srcRow, Col)
                sLen = Len(sText)
            End If
            If sLen > bestLens(TOP_K - 1) Then
                For slot = 0 To TOP_K - 1
                    If sText = bestStrs(slot) Then Exit For
                    If sLen > bestLens(slot) Then
                        For shiftIdx = TOP_K - 1 To slot + 1 Step -1
                            bestLens(shiftIdx) = bestLens(shiftIdx - 1)
                            bestStrs(shiftIdx) = bestStrs(shiftIdx - 1)
                        Next shiftIdx
                        bestLens(slot) = sLen
                        bestStrs(slot) = sText
                        Exit For
                    End If
                Next slot
            End If
NextAutoFitRow:
        Next v
        '
        SetFontBoldSafe m_measureLabel.Font, True ' Slight safety margin for bold cells
        Dim badgeExtra As Single
        badgeExtra = IIf(m_cols(Col).ColType = lbColColorBadge, m_measuredTextHeight + 4.5!, 0!)
        For slot = 0 To TOP_K - 1
            If bestLens(slot) > 0 Then
                m_measureLabel.Caption = bestStrs(slot)
                Dim candW As Single: candW = m_measureLabel.Width + m_padLeft + m_padRight + badgeExtra + 6!
                If candW > maxW Then maxW = candW
            End If
        Next slot
    End If
    '
    If m_showSummaryRow And m_cols(Col).SummaryType <> lbSumNone Then
        Dim sumDisp As String
        ComputeColumnSummaryInternal Col, True, sumDisp
        If LenB(sumDisp) > 0 Then
            SetFontBoldSafe m_measureLabel.Font, True
            m_measureLabel.Caption = sumDisp
            Dim sumW As Single: sumW = m_measureLabel.Width + m_padLeft + m_padRight + 6!
            If sumW > maxW Then maxW = sumW
        End If
    End If
    SetFontBoldSafe m_measureLabel.Font, m_fontBold
    '
    If MaxWidth > MIN_COL_WIDTH_PT And maxW > MaxWidth Then maxW = MaxWidth
    MeasureBestColumnWidth = SnapX(maxW)
End Function

Private Function VariantToHeaderString(ByRef v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsError(v) Then
        VariantToHeaderString = FormatErrorVariant(v)
    Else
        VariantToHeaderString = CStr(v)
    End If
End Function

Private Function SanitizeExcelFormat(ByVal nf As String) As String
    Dim s As String: s = Trim$(nf)
    If LenB(s) = 0 Or StrComp(s, "General", vbTextCompare) = 0 Or s = "@" Then Exit Function
    ' Strip trailing ;@ text section
    If Right$(s, 2) = ";@" Then s = Left$(s, Len(s) - 2)
    ' Strip [$-...] locale tags and [Color...]/[Red] etc. while keeping numeric conditions if needed
    Dim outS As String, i As Long, n As Long: n = Len(s)
    Dim ch As String, closePos As Long, tagInner As String
    i = 1
    Do While i <= n
        ch = Mid$(s, i, 1)
        If ch = "[" Then
            closePos = InStr(i + 1, s, "]")
            If closePos > i Then
                tagInner = Mid$(s, i + 1, closePos - i - 1)
                ' Keep elapsed time tokens [h], [m], [s]; strip locale [$-...] & color names
                Dim lowTag As String: lowTag = LCase$(tagInner)
                If lowTag = "h" Or lowTag = "hh" Or lowTag = "m" Or lowTag = "mm" Or lowTag = "s" Or lowTag = "ss" Then
                    outS = outS & Mid$(s, i, closePos - i + 1)
                End If
                i = closePos + 1
            Else
                outS = outS & ch
                i = i + 1
            End If
        ElseIf ch = "_" Or ch = "*" Then
            ' Excel width-skip (_x) and repeat-fill (*x) tokens take 1 following char
            i = i + 2
        Else
            outS = outS & ch
            i = i + 1
        End If
    Loop
    outS = Trim$(outS)
    If StrComp(outS, "General", vbTextCompare) = 0 Or outS = "@" Then Exit Function
    SanitizeExcelFormat = outS
End Function
Private Function FormatErrorVariant(ByRef v As Variant) As String
    On Error Resume Next
    Dim errCode As Long: errCode = CLng(v)
    If Err.Number <> 0 Then Err.Clear: FormatErrorVariant = "#Error": On Error GoTo 0: Exit Function
    On Error GoTo 0
    Select Case (errCode And &HFFFF&)
        Case 2000: FormatErrorVariant = "#NULL!"
        Case 2007: FormatErrorVariant = "#DIV/0!"
        Case 2015: FormatErrorVariant = "#VALUE!"
        Case 2023: FormatErrorVariant = "#REF!"
        Case 2029: FormatErrorVariant = "#NAME?"
        Case 2036: FormatErrorVariant = "#NUM!"
        Case 2042: FormatErrorVariant = "#N/A"
        Case Else: FormatErrorVariant = "#Error"
    End Select
End Function

Private Function FormatCellValue(ByRef rawVal As Variant, ByVal Col As Long) As String
    Dim vt As VbVarType: vt = VarType(rawVal)
    If vt = vbEmpty Or vt = vbNull Then Exit Function
    If vt = vbError Then
        FormatCellValue = FormatErrorVariant(rawVal)
        Exit Function
    End If
    If LenB(m_cols(Col).NumberFormat) > 0 Then
        On Error Resume Next
        FormatCellValue = Format$(rawVal, m_cols(Col).NumberFormat)
        If Err.Number = 0 Then
            On Error GoTo 0
            Exit Function
        End If
        Err.Clear
        On Error GoTo 0
    End If
    If vt = vbString Then
        FormatCellValue = rawVal
    Else
        FormatCellValue = CStr(rawVal)
    End If
End Function

Private Function FormatDisplayText(ByRef rawVal As Variant, ByVal Col As Long) As String
    If m_cols(Col).ColType = lbColColorBadge Then
        Dim dummyColor As Long, dummyHas As Boolean, badgeText As String
        ParseBadgeValue rawVal, False, 0, dummyColor, badgeText, dummyHas
        FormatDisplayText = badgeText
    Else
        FormatDisplayText = FormatCellValue(rawVal, Col)
    End If
End Function

Private Sub ParseBadgeValue(ByRef rawVal As Variant _
                          , ByVal hasOvr As Boolean _
                          , ByVal ovrColor As Long _
                          , ByRef outColor As Long _
                          , ByRef outText As String _
                          , ByRef outHasSwatch As Boolean)
    outHasSwatch = hasOvr
    outColor = ovrColor
    If IsEmpty(rawVal) Or IsNull(rawVal) Then
        outText = vbNullString
        Exit Sub
    End If
    If IsError(rawVal) Then
        outText = FormatErrorVariant(rawVal)
        Exit Sub
    End If
    Dim s As String: s = CStr(rawVal)
    Dim barPos As Long: barPos = InStr(1, s, "|")
    If barPos > 1 Then
        Dim leftPart As String: leftPart = Left$(s, barPos - 1)
        Dim parsedClr As Long
        If TryParseValidColorLong(leftPart, parsedClr) Then
            If Not hasOvr Then
                outColor = parsedClr
                outHasSwatch = True
            End If
            outText = Mid$(s, barPos + 1)
            Exit Sub
        End If
    End If
    outText = s
End Sub

Private Sub EnsureColumnStats(ByVal Col As Long)
    If m_cols(Col).StatsValid Then Exit Sub
    Dim minV As Double, maxV As Double, found As Boolean
    Dim r As Long, v As Variant
    For r = 0 To m_totalRows - 1
        v = m_data(Col, r)
        If Not IsEmpty(v) And Not IsError(v) Then
            If IsNumeric(v) And VarType(v) <> vbBoolean Then
                Dim d As Double: d = CDbl(v)
                If Not found Then
                    minV = d: maxV = d: found = True
                Else
                    If d < minV Then minV = d
                    If d > maxV Then maxV = d
                End If
            End If
        End If
    Next r
    If Not found Then
        m_cols(Col).MinVal = 0#: m_cols(Col).MaxVal = 100#
    Else
        If minV > 0# Then minV = 0# ' Anchor positive bars at 0
        m_cols(Col).MinVal = minV
        m_cols(Col).MaxVal = maxV
    End If
    m_cols(Col).StatsValid = True
End Sub

Private Sub InvalidateAllColumnStats()
    Dim c As Long
    For c = 0 To m_colCount - 1
        m_cols(c).StatsValid = False
    Next c
End Sub

Private Function CoerceEditedValue(ByVal textVal As String, ByRef prevVal As Variant, ByRef colFmt As String) As Variant
    Dim trimmed As String: trimmed = Trim$(textVal)
    If LenB(trimmed) = 0 Then
        CoerceEditedValue = Empty
        Exit Function
    End If
    Dim vt As VbVarType: vt = VarType(prevVal)
    Dim parsedNum As Double
    On Error Resume Next
    Select Case vt
        Case vbLong, vbInteger, vbByte
            If TryParseFilterNumber(trimmed, colFmt, parsedNum) Then
                If Abs(parsedNum - Round(parsedNum, 0)) <= 0.000000001# _
                    And parsedNum >= -2147483648# And parsedNum <= 2147483647# Then
                    CoerceEditedValue = CLng(Round(parsedNum, 0))
                Else
                    CoerceEditedValue = parsedNum
                End If
                If Err.Number = 0 Then On Error GoTo 0: Exit Function
            End If
        Case 20 ' vbLongLong (64-bit VBA)
            If TryParseFilterNumber(trimmed, colFmt, parsedNum) Then
                CoerceEditedValue = parsedNum
                If Err.Number = 0 Then On Error GoTo 0: Exit Function
            End If
        Case vbDouble, vbSingle, vbDecimal
            If TryParseFilterNumber(trimmed, colFmt, parsedNum) Then
                CoerceEditedValue = parsedNum
                If Err.Number = 0 Then On Error GoTo 0: Exit Function
            End If
        Case vbCurrency
            If TryParseFilterNumber(trimmed, colFmt, parsedNum) Then
                CoerceEditedValue = CCur(parsedNum)
                If Err.Number = 0 Then On Error GoTo 0: Exit Function
            End If
        Case vbDate
            If IsDate(trimmed) Then CoerceEditedValue = CDate(trimmed): If Err.Number = 0 Then On Error GoTo 0: Exit Function
        Case vbBoolean
            If LCase$(trimmed) = "true" Or trimmed = "1" Then CoerceEditedValue = True: On Error GoTo 0: Exit Function
            If LCase$(trimmed) = "false" Or trimmed = "0" Then CoerceEditedValue = False: On Error GoTo 0: Exit Function
    End Select
    Err.Clear
    On Error GoTo 0
    Dim prevBlank As Boolean
    If vt = vbEmpty Or vt = vbNull Or vt = vbError Then
        prevBlank = True
    ElseIf vt = vbString Then
        prevBlank = (LenB(prevVal) = 0)
    End If
    If prevBlank Then
        Dim fmtLow As String: fmtLow = LCase$(colFmt)
        If (InStr(1, fmtLow, "yy", vbBinaryCompare) > 0 Or InStr(1, fmtLow, "dd", vbBinaryCompare) > 0) And IsDate(trimmed) Then
            CoerceEditedValue = CDate(trimmed)
            Exit Function
        ElseIf TryParseFilterNumber(trimmed, colFmt, parsedNum) And Not (trimmed Like "*[DdEe]*") Then
            If InStr(1, colFmt, "$", vbBinaryCompare) > 0 Then
                On Error Resume Next
                CoerceEditedValue = CCur(parsedNum)
                If Err.Number = 0 Then On Error GoTo 0: Exit Function
                Err.Clear
                On Error GoTo 0
            End If
            CoerceEditedValue = parsedNum
            Exit Function
        ElseIf LenB(colFmt) = 0 And IsDate(trimmed) And (InStr(1, trimmed, "-", vbBinaryCompare) > 0 Or InStr(1, trimmed, "/", vbBinaryCompare) > 0) Then
            CoerceEditedValue = CDate(trimmed)
            Exit Function
        End If
    End If
    CoerceEditedValue = textVal
End Function

'-------------------------------------------------------------------------------
' Per-Row Linked Cell Style Map Helpers (O(1) lookup & O(S) batch insertion!)
'-------------------------------------------------------------------------------
Private Function FindCellStyleIndex(ByVal SourceRow As Long, ByVal Col As Long) As Long
    If SourceRow >= 0 And SourceRow < m_totalRows And m_cellStyleCount > 0 Then
        Dim curPlusOne As Long: curPlusOne = m_rowStyles(SourceRow).FirstCellStylePlusOne
        Do While curPlusOne > 0
            Dim idx As Long: idx = curPlusOne - 1
            If m_cellStyles(idx).Col = Col Then
                FindCellStyleIndex = idx
                Exit Function
            End If
            curPlusOne = m_cellStyles(idx).NextInRowPlusOne
        Loop
    End If
    FindCellStyleIndex = -1
End Function

Private Function FindOrCreateCellStyleIndex(ByVal SourceRow As Long, ByVal Col As Long) As Long
    Dim idx As Long: idx = FindCellStyleIndex(SourceRow, Col)
    If idx >= 0 Then
        FindOrCreateCellStyleIndex = idx
        Exit Function
    End If
    If m_cellStyleCount >= m_cellStyleCap Then
        m_cellStyleCap = IIf(m_cellStyleCap = 0, 32, m_cellStyleCap * 2)
        ReDim Preserve m_cellStyles(0 To m_cellStyleCap - 1)
    End If
    Dim emptyStyle As StyleFlags
    idx = m_cellStyleCount
    With m_cellStyles(idx)
        .SourceRow = SourceRow
        .Col = Col
        .Style = emptyStyle
        .NextInRowPlusOne = m_rowStyles(SourceRow).FirstCellStylePlusOne
    End With
    m_rowStyles(SourceRow).FirstCellStylePlusOne = idx + 1
    m_rowStyles(SourceRow).HasCellOverrides = True
    FindOrCreateCellStyleIndex = idx
    m_cellStyleCount = m_cellStyleCount + 1
End Function

Private Sub RebuildCellStyleRowLinks()
    Dim r As Long, i As Long, sRow As Long
    For r = 0 To m_totalRows - 1
        m_rowStyles(r).FirstCellStylePlusOne = 0
        m_rowStyles(r).HasCellOverrides = False
    Next r
    For i = 0 To m_cellStyleCount - 1
        sRow = m_cellStyles(i).SourceRow
        If sRow >= 0 And sRow < m_totalRows Then
            m_cellStyles(i).NextInRowPlusOne = m_rowStyles(sRow).FirstCellStylePlusOne
            m_rowStyles(sRow).FirstCellStylePlusOne = i + 1
            m_rowStyles(sRow).HasCellOverrides = True
        End If
    Next i
End Sub

Private Sub ShiftCellStyleRows(ByVal fromSourceRow As Long, ByVal delta As Long)
    Dim i As Long
    For i = 0 To m_cellStyleCount - 1
        If m_cellStyles(i).SourceRow >= fromSourceRow Then
            m_cellStyles(i).SourceRow = m_cellStyles(i).SourceRow + delta
        End If
    Next i
End Sub

Private Sub RemoveAndShiftCellStyles(ByVal deletedSourceRow As Long)
    If m_cellStyleCount = 0 Then Exit Sub
    Dim i As Long, writeIdx As Long
    For i = 0 To m_cellStyleCount - 1
        If m_cellStyles(i).SourceRow <> deletedSourceRow Then
            If m_cellStyles(i).SourceRow > deletedSourceRow Then
                m_cellStyles(i).SourceRow = m_cellStyles(i).SourceRow - 1
            End If
            If writeIdx <> i Then m_cellStyles(writeIdx) = m_cellStyles(i)
            writeIdx = writeIdx + 1
        End If
    Next i
    m_cellStyleCount = writeIdx
    RebuildCellStyleRowLinks
End Sub

'-------------------------------------------------------------------------------
' Data Capacity, Scroll Helpers, Validation & DPI Pixel Math
'-------------------------------------------------------------------------------
Private Sub InitDefaultColumn(ByVal Col As Long)
    With m_cols(Col)
        .Header = "Column " & CStr(Col + 1)
        .Width = SnapX(75!)
        .FlexWeight = 0!
        .Left = 0!
        .IsFrozen = False
        .Align = fmTextAlignLeft
        .NumberFormat = vbNullString
        .ColType = lbColText
        .Visible = True
        .Revealed = False
        .Sortable = True
        .Editable = False
        .SummaryType = lbSumNone
        .SummaryText = vbNullString
        .HasPickList = False
        .PickListStrict = False
        .PickListCount = 0
        Erase .PickListItems
        .FilterText = vbNullString
        .HasValueSet = False
        .AllowedSetCount = 0
        Erase .AllowedValues
        .ValueSetSummary = vbNullString
        .HasCondFilter = False
        .CondOp1 = copNone
        .CondVal1 = vbNullString
        .CondJoinOr = False
        .CondOp2 = copNone
        .CondVal2 = vbNullString
        .CondSummary = vbNullString
        .DataBarColor = RGB(191, 219, 254)
        .StatsValid = False
    End With
End Sub

Private Sub AutoDistributeZeroWidths()
    If Not m_isInitialized Then Exit Sub
    If m_colCount = 1 And m_cols(0).Width = SnapX(75!) Then
        m_cols(0).Width = SnapX(MaxSng(MIN_COL_WIDTH_PT, m_hostFrame.InsideWidth - GutterWidthPt() - 2!))
    End If
End Sub

Private Function NearestVisibleColumn(ByVal fromCol As Long) As Long
    Dim c As Long
    For c = MaxLng(0, fromCol + 1) To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            NearestVisibleColumn = c
            Exit Function
        End If
    Next c
    For c = MinLng(m_colCount - 1, fromCol - 1) To 0 Step -1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            NearestVisibleColumn = c
            Exit Function
        End If
    Next c
    NearestVisibleColumn = -1
End Function

Private Function SnapSpanEndpointToVisible(ByVal endCol As Long, ByVal otherCol As Long) As Long
    Dim c As Long
    If endCol < otherCol Then
        For c = endCol + 1 To otherCol
            If m_cols(c).Visible And m_cols(c).Width > 0! Then
                SnapSpanEndpointToVisible = c
                Exit Function
            End If
        Next c
    ElseIf endCol > otherCol Then
        For c = endCol - 1 To otherCol Step -1
            If m_cols(c).Visible And m_cols(c).Width > 0! Then
                SnapSpanEndpointToVisible = c
                Exit Function
            End If
        Next c
    End If
    SnapSpanEndpointToVisible = NearestVisibleColumn(endCol)
End Function

Private Function IsVisibleCol(ByVal Col As Long) As Boolean
    If Col < 0 Or Col >= m_colCount Then Exit Function
    IsVisibleCol = (m_cols(Col).Visible And m_cols(Col).Width > 0!)
End Function

Private Sub SanitizeHiddenColumn(ByVal hiddenCol As Long)
    If m_inputState.Active And m_inputState.Col = hiddenCol Then CancelActiveInput False
    If m_fltDropOpen And m_fltDropMode = dpmFilter And m_fltDropCol = hiddenCol Then CloseFilterDropdown
    If m_ctxMenuOpen And m_ctxCol = hiddenCol Then CloseContextMenu
    If m_clrPickOpen And m_clrPickCol = hiddenCol Then CloseColorPicker
    If m_hoverFilterBtnCol = hiddenCol Then m_hoverFilterBtnCol = -1
    '
    If FirstVisibleColumn() < 0 Then
        ClearCellSelectionState
        Exit Sub
    End If
    '
    If m_activeCol = hiddenCol Or Not IsVisibleCol(m_activeCol) Then
        m_activeCol = NearestVisibleColumn(hiddenCol)
    End If
    '
    If m_hasCellSelection Then
        Dim origAnchor As Long: origAnchor = m_anchorCol
        Dim origFocus As Long: origFocus = m_focusCol
        If Not IsVisibleCol(m_anchorCol) Then
            m_anchorCol = SnapSpanEndpointToVisible(origAnchor, origFocus)
        End If
        If Not IsVisibleCol(m_focusCol) Then
            m_focusCol = SnapSpanEndpointToVisible(origFocus, origAnchor)
        End If
        If m_anchorCol >= 0 And m_focusCol >= 0 Then
            m_selCol1 = MinLng(m_anchorCol, m_focusCol)
            m_selCol2 = MaxLng(m_anchorCol, m_focusCol)
        Else
            ClearCellSelectionState
        End If
    End If
End Sub

Private Sub EnsureDataCapacity(ByVal minRows As Long, ByVal minCols As Long)
    Dim needRows As Long: needRows = IIf(minRows < 16, 16, minRows)
    Dim needCols As Long: needCols = IIf(minCols < 1, 1, minCols)
    '
    If needRows <= m_rowCap And needCols <= m_colCap And m_rowCap > 0 Then Exit Sub
    '
    Dim newRowCap As Long: newRowCap = m_rowCap
    If needRows > newRowCap Then
        newRowCap = IIf(newRowCap = 0, needRows, MaxLng(needRows, newRowCap * 2))
    End If
    '
    Dim newColCap As Long: newColCap = MaxLng(m_colCap, needCols)
    '
    If m_rowCap = 0 Then
        ReDim m_data(0 To newColCap - 1, 0 To newRowCap - 1)
        ReDim m_selected(0 To newRowCap - 1)
        ReDim m_rowStyles(0 To newRowCap - 1)
    ElseIf newColCap = m_colCap Then
        ' Fast O(1) last-dimension ReDim Preserve!
        ReDim Preserve m_data(0 To newColCap - 1, 0 To newRowCap - 1)
        ReDim Preserve m_selected(0 To newRowCap - 1)
        ReDim Preserve m_rowStyles(0 To newRowCap - 1)
    Else
        Dim grown() As Variant
        ReDim grown(0 To newColCap - 1, 0 To newRowCap - 1)
        Dim r As Long, c As Long
        For r = 0 To m_totalRows - 1
            For c = 0 To m_colCount - 1
                grown(c, r) = m_data(c, r)
            Next c
        Next r
        m_data = grown
        If newRowCap > m_rowCap Then
            ReDim Preserve m_selected(0 To newRowCap - 1)
            ReDim Preserve m_rowStyles(0 To newRowCap - 1)
        End If
    End If
    '
    If newColCap > m_colCap Then
        ReDim Preserve m_cols(0 To newColCap - 1)
        m_colCap = newColCap
    End If
    m_rowCap = newRowCap
End Sub

Private Sub CaptureTrackedActiveSrc()
    If Not m_hasTrackedActiveSrc Then
        m_trackedActiveSrc = ActiveSourceRow()
        m_hasTrackedActiveSrc = True
    End If
End Sub

Private Sub ApplyRestoredActiveSrcInMemory(ByVal srcRow As Long)
    If srcRow < 0 Then
        m_activeViewRow = -1
        m_anchorViewRow = -1
        ClearCellSelectionState
        Exit Sub
    End If
    Dim v As Long
    If m_viewCount = m_totalRows And m_sortCount = 0 Then
        v = IIf(srcRow < m_totalRows, srcRow, -1)
    Else
        v = -1
        Dim i As Long
        For i = 0 To m_viewCount - 1
            If m_viewMap(i) = srcRow Then
                v = i
                Exit For
            End If
        Next i
    End If
    m_activeViewRow = v
    m_anchorViewRow = v
    If m_hasCellSelection Then
        If v >= 0 Then
            SetSingleCellRect v, ClampLng(m_activeCol, 0, m_colCount - 1)
        Else
            ClearCellSelectionState
        End If
    End If
End Sub

Private Sub EnsureProjectionCurrent()
    If Not m_dirtyData Then Exit Sub
    Dim hadTrack As Boolean: hadTrack = m_hasTrackedActiveSrc
    Dim trackSrc As Long
    If hadTrack Then
        trackSrc = m_trackedActiveSrc
    Else
        trackSrc = ActiveSourceRow()
        hadTrack = (trackSrc >= 0)
    End If
    m_dirtyData = False
    m_hasTrackedActiveSrc = False
    m_trackedActiveSrc = -1
    RebuildProjection
    If hadTrack Then ApplyRestoredActiveSrcInMemory trackSrc
End Sub

Private Sub RequestRefresh(ByVal DataChanged As Boolean, ByVal LayoutChanged As Boolean)
    If m_updateDepth > 0 Or Not m_isInitialized Then
        If DataChanged Then
            CaptureTrackedActiveSrc
            m_dirtyData = True
        End If
        If LayoutChanged Then m_dirtyLayout = True
        m_dirtyViewport = True
        Exit Sub
    End If
    If DataChanged Then
        CaptureTrackedActiveSrc
        m_dirtyData = True
    End If
    If m_dirtyData Then EnsureProjectionCurrent
    If LayoutChanged Then UpdateLayout
    RefreshAll
End Sub

Private Function SnapScrollTopPt(ByVal topPt As Single, ByVal maxTop As Single) As Single
    Dim cTop As Single: cTop = ClampSng(topPt, 0!, maxTop)
    If cTop <= 0! Or cTop >= maxTop Then
        SnapScrollTopPt = cTop
    ElseIf Not m_scaledScrollMode Or CDbl(maxTop) * m_ptToPxY >= CDbl(MaxLng(1, m_viewCount)) Then
        SnapScrollTopPt = ClampSng(SnapY(cTop), 0!, maxTop)
    Else
        SnapScrollTopPt = cTop
    End If
End Function

Private Sub SetScrollVertical(ByVal newTop As Single)
    If Not m_isInitialized Then Exit Sub
    Dim maxTop As Single: maxTop = MaxSng(0!, m_bodyFrame.ScrollHeight - m_bodyFrame.InsideHeight)
    Dim clamped As Single: clamped = SnapScrollTopPt(newTop, maxTop)
    m_tier2ScrollCarry = 0!
    m_inScrollSync = True
    m_bodyFrame.ScrollTop = clamped
    If m_frozenBodyFrame.Visible Then m_frozenBodyFrame.ScrollTop = clamped
    m_inScrollSync = False
End Sub

Private Sub SetScrollHorizontal(ByVal newLeft As Single)
    If Not m_isInitialized Then Exit Sub
    Dim maxLeft As Single: maxLeft = MaxSng(0!, m_bodyFrame.ScrollWidth - m_bodyFrame.InsideWidth)
    Dim clamped As Single: clamped = ClampSng(newLeft, 0!, maxLeft)
    m_inScrollSync = True
    m_bodyFrame.ScrollLeft = clamped
    If m_headerFrame.Visible Then m_headerFrame.ScrollLeft = clamped
    If m_hasSummaryPane And m_summaryBuilt Then m_summaryFrame.ScrollLeft = clamped
    If m_viewCount = 0 And Not m_emptyLabel Is Nothing Then
        If m_emptyLabel.Visible Then m_emptyLabel.Left = clamped
    Else
        EnsureHorizontalRevealAt clamped, m_bodyFrame.ScrollTop
    End If
    m_inScrollSync = False
End Sub

Private Sub SetScrollPositions(ByVal newLeft As Single, ByVal newTop As Single)
    SetScrollHorizontal newLeft
    SetScrollVertical newTop
End Sub

Private Sub ScrollToTopViewRow(ByVal topRow As Long)
    Dim visRows As Long: visRows = MaxLng(1, FullVisibleRows())
    Dim maxTopRow As Long: maxTopRow = MaxLng(0, m_viewCount - visRows)
    Dim clampedRow As Long: clampedRow = ClampLng(topRow, 0, maxTopRow)
    If maxTopRow = 0 Then
        SetScrollVertical 0!
    Else
        Dim maxScroll As Single: maxScroll = MaxSng(0!, m_bodyFrame.ScrollHeight - m_bodyFrame.InsideHeight)
        SetScrollVertical CSng(CDbl(clampedRow) / CDbl(maxTopRow)) * maxScroll
    End If
End Sub

Private Function FullVisibleRows() As Long
    If Not m_isInitialized Or m_rowHeight <= 0! Then Exit Function
    FullVisibleRows = Int(m_bodyFrame.InsideHeight / m_rowHeight)
End Function

Private Function ActiveSourceRow() As Long
    If m_activeViewRow >= 0 And m_activeViewRow < m_viewCount Then
        ActiveSourceRow = m_viewMap(m_activeViewRow)
    Else
        ActiveSourceRow = -1
    End If
End Function

Private Sub RestoreActiveSourceRow(ByVal srcRow As Long)
    ApplyRestoredActiveSrcInMemory srcRow
    If m_isInitialized And m_updateDepth = 0 Then RefreshViewport False
End Sub

Private Sub ClearCellSelectionState()
    m_hasCellSelection = False
    m_selRow1 = -1
    m_selRow2 = -1
    m_selCol1 = -1
    m_selCol2 = -1
    m_focusViewRow = -1
End Sub

Private Sub SetSingleCellRect(ByVal vRow As Long, ByVal colIdx As Long)
    m_hasCellSelection = True
    m_anchorViewRow = vRow
    m_anchorCol = colIdx
    m_focusViewRow = vRow
    m_focusCol = colIdx
    m_selRow1 = vRow
    m_selRow2 = vRow
    m_selCol1 = colIdx
    m_selCol2 = colIdx
End Sub

Private Sub SetSourceRowSelected(ByVal srcRow As Long, ByVal selFlag As Boolean)
    If m_selected(srcRow) <> selFlag Then
        m_selected(srcRow) = selFlag
        If selFlag Then
            m_selectedSourceCount = m_selectedSourceCount + 1
        ElseIf m_selectedSourceCount > 0 Then
            m_selectedSourceCount = m_selectedSourceCount - 1
        End If
    End If
End Sub

Private Sub ClearAllSelectedFlags()
    If m_selectedSourceCount = 0 Or m_totalRows = 0 Then
        m_selectedSourceCount = 0
        Exit Sub
    End If
    Dim s As Long
    For s = 0 To m_totalRows - 1
        m_selected(s) = False
    Next s
    m_selectedSourceCount = 0
End Sub

Private Function ResolvedTextColumn() As Long
    If m_textColumn >= 0 And m_textColumn < m_colCount Then
        ResolvedTextColumn = m_textColumn
        Exit Function
    End If
    Dim c As Long
    For c = 0 To m_colCount - 1
        If m_cols(c).Visible And m_cols(c).Width > 0! Then
            ResolvedTextColumn = c
            Exit Function
        End If
    Next c
    ResolvedTextColumn = 0
End Function

Private Sub CheckColBounds(ByVal Col As Long, ByRef procName As String)
    If Col < 0 Or Col >= m_colCount Then
        Err.Raise 381, TypeName(Me) & "." & procName, "Column index out of range."
    End If
End Sub

Private Function ValidateViewRow(ByRef v As Variant, ByRef procName As String) As Long
    If Not IsNumeric(v) Then Err.Raise 381, TypeName(Me) & "." & procName, "Invalid row index."
    Dim idx As Long: idx = CLng(v)
    If idx < 0 Or idx >= m_viewCount Then
        Err.Raise 381, TypeName(Me) & "." & procName, "Invalid row index."
    End If
    ValidateViewRow = idx
End Function

Private Function ValidateColIndex(ByRef v As Variant, ByRef procName As String, ByVal allowMinusOne As Boolean) As Long
    If Not IsNumeric(v) Then Err.Raise -2147024809, TypeName(Me) & "." & procName, "Invalid column argument."
    Dim idx As Long: idx = CLng(v)
    If idx < IIf(allowMinusOne, -1, 0) Then
        Err.Raise -2147024809, TypeName(Me) & "." & procName, "Invalid column argument."
    End If
    If idx >= m_colCount And allowMinusOne Then
        Err.Raise -2147024809, TypeName(Me) & "." & procName, "Invalid column argument."
    End If
    ValidateColIndex = idx
End Function

Private Function ArrayDimensions(ByRef arr As Variant) As Long
    If Not IsArray(arr) Then Exit Function
    Dim d As Long, tmp As Long
    On Error Resume Next
    Do
        d = d + 1
        tmp = LBound(arr, d)
    Loop Until Err.Number <> 0
    Err.Clear
    On Error GoTo 0
    ArrayDimensions = d - 1
End Function

Private Function VariantsEqual(ByRef a As Variant, ByRef b As Variant) As Boolean
    Dim vtA As VbVarType: vtA = VarType(a)
    Dim vtB As VbVarType: vtB = VarType(b)
    If vtA = vbEmpty Or vtB = vbEmpty Then
        VariantsEqual = (vtA = vtB)
        Exit Function
    End If
    If vtA = vbNull Or vtB = vbNull Then
        VariantsEqual = (vtA = vtB)
        Exit Function
    End If
    If vtA = vbError Or vtB = vbError Then
        If vtA = vtB Then VariantsEqual = (CLng(a) = CLng(b))
        Exit Function
    End If
    If IsObject(a) Or IsObject(b) Then
        If IsObject(a) And IsObject(b) Then VariantsEqual = (a Is b)
        Exit Function
    End If
    If (vtA = vbBoolean) <> (vtB = vbBoolean) Then Exit Function
    If (vtA = vbString) <> (vtB = vbString) Then Exit Function
    On Error Resume Next
    VariantsEqual = (a = b)
    If Err.Number <> 0 Then Err.Clear: VariantsEqual = False
    On Error GoTo 0
End Function

Private Function IsShiftDown() As Boolean
    #If Mac Then
    #Else
        IsShiftDown = CBool(GetKeyState(vbKeyShift) And KEY_PRESSED_MASK)
    #End If
End Function

Private Function IsCtrlDown() As Boolean
    #If Mac Then
    #Else
        IsCtrlDown = CBool(GetKeyState(vbKeyControl) And KEY_PRESSED_MASK)
    #End If
End Function

Private Sub InitDPI()
    Dim ppiX As Long: ppiX = 96
    Dim ppiY As Long: ppiY = 96
    #If Mac Then
    #Else
        #If VBA7 Then
            Dim hDC As LongPtr
        #Else
            Dim hDC As Long
        #End If
        hDC = GetDC(0)
        If hDC <> 0 Then
            Dim dx As Long: dx = GetDeviceCaps(hDC, LOGPIXELSX)
            Dim dy As Long: dy = GetDeviceCaps(hDC, LOGPIXELSY)
            ReleaseDC 0, hDC
            If dx > 0 Then ppiX = dx
            If dy > 0 Then ppiY = dy
        End If
    #End If
    m_pxToPtX = 72! / CSng(ppiX)
    m_pxToPtY = 72! / CSng(ppiY)
    m_ptToPxX = CDbl(ppiX) / 72#
    m_ptToPxY = CDbl(ppiY) / 72#
    ' Exact 1-device-pixel HIMETRIC line thickness ((HIMETRIC * DPI) >= 2540) across 100%..300% DPI!
    m_linePtX = CSng(CDbl(Int(2540# / CDbl(ppiX)) + 1) * 72# / 2540# + 0.005#)
    m_linePtY = CSng(CDbl(Int(2540# / CDbl(ppiY)) + 1) * 72# / 2540# + 0.005#)
End Sub

Private Function SnapX(ByVal pts As Single) As Single
    SnapX = CSng(CLng(CDbl(pts) * m_ptToPxX)) * m_pxToPtX
End Function

Private Function SnapY(ByVal pts As Single) As Single
    SnapY = CSng(CLng(CDbl(pts) * m_ptToPxY)) * m_pxToPtY
End Function

Private Function ResolveNativeColor(ByVal col As Long) As Long
    If (col And &H80000000) <> 0 Then
        Select Case (col And &HFF&)
            Case 0:  ResolveNativeColor = RGB(200, 200, 200) ' vbScrollBars
            Case 1:  ResolveNativeColor = RGB(0, 78, 152)    ' vbDesktop
            Case 2:  ResolveNativeColor = RGB(0, 120, 215)   ' vbActiveTitleBar
            Case 3:  ResolveNativeColor = RGB(128, 128, 128) ' vbInactiveTitleBar
            Case 4:  ResolveNativeColor = RGB(240, 240, 240) ' vbMenuBar
            Case 5:  ResolveNativeColor = RGB(255, 255, 255) ' vbWindowBackground
            Case 6:  ResolveNativeColor = RGB(100, 100, 100) ' vbWindowFrame
            Case 7:  ResolveNativeColor = RGB(0, 0, 0)       ' vbMenuText
            Case 8:  ResolveNativeColor = RGB(0, 0, 0)       ' vbWindowText
            Case 9:  ResolveNativeColor = RGB(255, 255, 255) ' vbTitleBarText
            Case 10: ResolveNativeColor = RGB(180, 180, 180) ' vbActiveBorder
            Case 11: ResolveNativeColor = RGB(244, 247, 252) ' vbInactiveBorder
            Case 12: ResolveNativeColor = RGB(171, 171, 171) ' vbApplicationWorkspace
            Case 13: ResolveNativeColor = RGB(0, 120, 215)   ' vbHighlight
            Case 14: ResolveNativeColor = RGB(255, 255, 255) ' vbHighlightText
            Case 15: ResolveNativeColor = RGB(240, 240, 240) ' vbButtonFace
            Case 16: ResolveNativeColor = RGB(160, 160, 160) ' vbButtonShadow
            Case 17: ResolveNativeColor = RGB(109, 109, 109) ' vbGrayText
            Case 18: ResolveNativeColor = RGB(0, 0, 0)       ' vbButtonText
            Case 19: ResolveNativeColor = RGB(67, 78, 84)    ' vbInactiveCaptionText
            Case 20: ResolveNativeColor = RGB(255, 255, 255) ' vb3DHighlight
            Case 21: ResolveNativeColor = RGB(105, 105, 105) ' vb3DDKShadow
            Case 22: ResolveNativeColor = RGB(227, 227, 227) ' vb3DLight
            Case 23: ResolveNativeColor = RGB(0, 0, 0)       ' vbInfoText
            Case 24: ResolveNativeColor = RGB(255, 255, 225) ' vbInfoBackground
            Case Else: ResolveNativeColor = RGB(240, 240, 240)
        End Select
    Else
        ResolveNativeColor = col And &HFFFFFF
    End If
End Function

Private Function BlendColor(ByVal baseRGB As Long, ByVal mixRGB As Long, ByVal ratio As Single) As Long
    Dim c1 As Long: c1 = ResolveNativeColor(baseRGB)
    Dim c2 As Long: c2 = ResolveNativeColor(mixRGB)
    Dim t As Single: t = ClampSng(ratio, 0!, 1!)
    Dim r1 As Long: r1 = c1 And &HFF&
    Dim g1 As Long: g1 = (c1 \ &H100&) And &HFF&
    Dim b1 As Long: b1 = (c1 \ &H10000) And &HFF&
    Dim r2 As Long: r2 = c2 And &HFF&
    Dim g2 As Long: g2 = (c2 \ &H100&) And &HFF&
    Dim b2 As Long: b2 = (c2 \ &H10000) And &HFF&
    BlendColor = RGB(CLng(r1 + (r2 - r1) * t) _
        , CLng(g1 + (g2 - g1) * t) _
        , CLng(b1 + (b2 - b1) * t))
End Function

Private Function MaxSng(ByVal a As Single, ByVal b As Single) As Single
    If a > b Then MaxSng = a Else MaxSng = b
End Function

Private Function MinSng(ByVal a As Single, ByVal b As Single) As Single
    If a < b Then MinSng = a Else MinSng = b
End Function

Private Function ClampSng(ByVal v As Single, ByVal minV As Single, ByVal maxV As Single) As Single
    If v < minV Then
        ClampSng = minV
    ElseIf v > maxV Then
        ClampSng = maxV
    Else
        ClampSng = v
    End If
End Function

Private Function MaxLng(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxLng = a Else MaxLng = b
End Function

Private Function MinLng(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinLng = a Else MinLng = b
End Function

Private Function ClampLng(ByVal v As Long, ByVal minV As Long, ByVal maxV As Long) As Long
    If v < minV Then
        ClampLng = minV
    ElseIf v > maxV Then
        ClampLng = maxV
    Else
        ClampLng = v
    End If
End Function
