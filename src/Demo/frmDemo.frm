VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDemo 
   Caption         =   "Demo"
   ClientHeight    =   1440
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3045
   OleObjectBlob   =   "frmDemo.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmDemo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents m_grid As CustomListBox
Attribute m_grid.VB_VarHelpID = -1

' Demo-only scenario controls (Search, Filter, Freeze, AutoFit & Grid now live inside CustomListBox!)
Private WithEvents m_btnMulti As MSForms.CommandButton
Attribute m_btnMulti.VB_VarHelpID = -1
Private WithEvents m_btnStress As MSForms.CommandButton
Attribute m_btnStress.VB_VarHelpID = -1
Private m_lblTitle As MSForms.Label
Private m_lblInfo As MSForms.Label

Private Sub btnClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_Initialize()
    Me.Caption = "VBA-CustomListBox Demo  -  Virtualized Grid, Freeze Panes, Sort & Filter"
    Me.Width = 660
    Me.Height = 455
    Me.BackColor = RGB(248, 250, 252)
    '
    With btnClose
        .Left = 0
        .Top = 0
        .Width = 0
        .Height = 0
        .Cancel = True
    End With
    '
    BuildDemoHeader
    '
    ' Reposition Frame1 for the self-contained CustomListBox
    With Me.Frame1
        .Left = 10
        .Top = 34
        .Width = Me.InsideWidth - 20
        .Height = Me.InsideHeight - 60
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(203, 213, 225)
        .SpecialEffect = fmSpecialEffectFlat
    End With
    '
    Set m_grid = CustomListBox.Init(Me.Frame1)
    m_grid.BeginUpdate
    ConfigureGridColumns
    PopulateSampleData 2500
    m_grid.EndUpdate
    '
    CenterFormOnApplication Me
    EnableMouseScroll Me
End Sub

Public Sub CenterFormOnApplication(ByVal uForm As MSForms.UserForm)
    If uForm Is Nothing Then Exit Sub
    If Application.WindowState = xlMinimized Then Exit Sub
    '
    Dim leftOffset As Single
    Dim topOffset As Single
    Dim iUnk As IUnknown:   Set iUnk = uForm
    Dim oForm As Object:    Set oForm = iUnk
    '
    leftOffset = (Application.Width - oForm.Width) / 2
    topOffset = (Application.Height - oForm.Height) / 2
    If leftOffset < 0 Then leftOffset = 0
    If topOffset < 0 Then topOffset = 0
    '
    oForm.StartUpPosition = 0
    oForm.Left = Application.Left + leftOffset
    oForm.Top = Application.Top + topOffset
End Sub

Private Sub UserForm_Terminate()
    Set m_grid = Nothing
End Sub

Private Sub Frame1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not m_grid Is Nothing Then m_grid.OnHostExit CommitChanges:=True
End Sub

Private Sub UserForm_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_grid Is Nothing Then m_grid.OnHostExit CommitChanges:=True
End Sub

Private Sub BuildDemoHeader()
    Set m_lblTitle = Me.Controls.Add("Forms.Label.1", "lblDemoTitle", True)
    With m_lblTitle
        .Caption = "Employee Directory  (Built-in Toolbar, Freeze Panes & Virtualized Rows)"
        .Left = 10
        .Top = 10
        .Width = 420
        .Height = 16
        .Font.Name = "Segoe UI"
        .Font.Size = 9.75
        .Font.Bold = True
        .ForeColor = RGB(30, 41, 59)
        .BackStyle = fmBackStyleTransparent
    End With
    '
    Set m_btnMulti = AddDemoButton("btnMulti", "Select: Extended", Me.InsideWidth - 178, 88)
    Set m_btnStress = AddDemoButton("btnStress", "Load 25k Rows", Me.InsideWidth - 86, 76)
    '
    Set m_lblInfo = Me.Controls.Add("Forms.Label.1", "lblTips", True)
    With m_lblInfo
        .Left = 10
        .Top = Me.InsideHeight - 20
        .Width = Me.InsideWidth - 20
        .Height = 14
        .Font.Name = "Segoe UI"
        .Font.Size = 8.25
        .ForeColor = RGB(100, 116, 139)
        .BackStyle = fmBackStyleTransparent
        .Caption = "Tips: Drag/Shift+Click -> Type + Ctrl+Enter = Fill | Right-Click = Menu / Pick Color | Ctrl+C/V = Copy/Paste | Ctrl+Z = Undo | Ctrl+F = Search"
    End With
End Sub

Private Function AddDemoButton(ByVal ctlName As String _
                             , ByVal cap As String _
                             , ByVal leftPt As Single _
                             , ByVal widthPt As Single) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Me.Controls.Add("Forms.CommandButton.1", ctlName, True)
    With btn
        .Caption = cap
        .Left = leftPt
        .Top = 6
        .Width = widthPt
        .Height = 22
        .Font.Name = "Segoe UI"
        .Font.Size = 8.25
        .BackColor = RGB(241, 245, 249)
    End With
    Set AddDemoButton = btn
End Function

Private Sub ConfigureGridColumns()
    With m_grid
        .BeginUpdate
        .ColumnCount = 9
        .ShowToolbar = True
        .ToolbarItems = lbToolAll
        .ShowHeaders = True
        .ShowFilters = True
        .ShowFooter = True
        .FrozenColumns = 2
        .MultiSelect = fmMultiSelectExtended
        .GridLines = lbGridBoth
        '
        .ConfigureColumn 0, "ID", 52, fmTextAlignRight, "00000", lbColText, False, True
        .ConfigureColumn 1, "Employee", 130, fmTextAlignLeft, "", lbColText, True, True
        .ConfigureColumn 2, "Department", 105, fmTextAlignLeft, "", lbColColorBadge, True, True
        .ConfigureColumn 3, "Region", 85, fmTextAlignLeft, "", lbColText, True, True
        .ConfigureColumn 4, "Hire Date", 78, fmTextAlignCenter, "yyyy-mm-dd", lbColText, True, True
        .ConfigureColumn 5, "Salary", 88, fmTextAlignRight, "$#,##0", lbColText, True, True
        .ConfigureColumn 6, "YoY Delta", 72, fmTextAlignRight, "+0.0%;-0.0%;0.0%", lbColText, True, True
        .ConfigureColumn 7, "Score", 95, fmTextAlignRight, "0.0", lbColDataBar, True, True, RGB(191, 219, 254)
        .ConfigureColumn 8, "Active", 54, fmTextAlignCenter, "", lbColCheckBox, True, True
        '
        .SetColumnPickList 3, "AMER - New York;AMER - Chicago;EMEA - London;EMEA - Zurich;APAC - Singapore", False
        .SetColumnSummary 0, lbSumCustom, "Totals"
        .SetColumnSummary 1, lbSumCount
        .SetColumnSummary 5, lbSumSum
        .SetColumnSummary 7, lbSumAverage
        .SetColumnSummary 8, lbSumCount
        .EndUpdate
    End With
End Sub

Private Sub PopulateSampleData(ByVal rowCount As Long)
    Dim firstNames As Variant
    firstNames = Array("Cristian", "Elena", "Marcus", "Sofia", "Liam", "Nadia", "Lucas", "Hannah", "Mateo", "Clara")
    Dim lastNames As Variant
    lastNames = Array("Buse", "Vance", "Sterling", "Lindqvist", "Kowalski", "Chen", "Moreau", "Patel", "Silva", "Novak")
    Dim depts As Variant
    depts = Array( _
        CStr(RGB(59, 130, 246)) & "|Engineering" _
        , CStr(RGB(16, 185, 129)) & "|Quant Research" _
        , CStr(RGB(245, 158, 11)) & "|Product" _
        , CStr(RGB(139, 92, 246)) & "|Architecture" _
        , CStr(RGB(236, 72, 153)) & "|Operations")
    Dim regions As Variant
    regions = Array("EMEA - London", "AMER - New York", "APAC - Singapore", "EMEA - Zurich", "AMER - Chicago")
    '
    Dim arr() As Variant
    ReDim arr(0 To rowCount - 1, 0 To 8)
    '
    Dim i As Long
    Randomize 42
    For i = 0 To rowCount - 1
        arr(i, 0) = i + 1
        arr(i, 1) = CStr(firstNames(i Mod 10)) & " " & CStr(lastNames((i * 3 + 1) Mod 10))
        arr(i, 2) = depts((i + (i \ 5) + (i \ 7)) Mod 5)
        arr(i, 3) = regions((i * 2 + (i \ 3)) Mod 5)
        arr(i, 4) = DateSerial(2016 + (i Mod 9), 1 + (i Mod 12), 1 + ((i * 5) Mod 27))
        arr(i, 5) = CCur(55000 + ((i * 7919) Mod 115000))
        arr(i, 6) = Round(((Rnd() - 0.35) * 0.3), 3)
        arr(i, 7) = Round(35 + Rnd() * 65, 1)
        arr(i, 8) = ((i Mod 4) <> 0)
    Next i
    '
    m_grid.BeginUpdate
    m_grid.LoadArray arr, HasHeaders:=False
    If rowCount > 2 Then
        m_grid.SetCellStyle 2, 1, RGB(254, 249, 195), RGB(133, 77, 14), True
    End If
    m_grid.EndUpdate
End Sub

Private Sub m_grid_FormatCell(ByVal SourceRow As Long _
                            , ByVal Col As Long _
                            , ByVal Value As Variant _
                            , ByRef BackColor As Long _
                            , ByRef ForeColor As Long _
                            , ByRef Bold As Boolean)
    If Col = 6 And IsNumeric(Value) Then
        If CDbl(Value) < 0# Then
            ForeColor = RGB(220, 38, 38)
            Bold = True
        ElseIf CDbl(Value) >= 0.12 Then
            ForeColor = RGB(22, 163, 74)
            Bold = True
        End If
    ElseIf Col = 5 And IsNumeric(Value) Then
        If CDbl(Value) >= 145000# Then
            BackColor = RGB(240, 253, 244)
            ForeColor = RGB(21, 128, 61)
            Bold = True
        End If
    End If
End Sub

Private Sub m_btnMulti_Click()
    m_grid.ExitEditMode True
    Select Case m_grid.MultiSelect
        Case fmMultiSelectSingle
            m_grid.MultiSelect = fmMultiSelectMulti
            m_btnMulti.Caption = "Select: Multi"
        Case fmMultiSelectMulti
            m_grid.MultiSelect = fmMultiSelectExtended
            m_btnMulti.Caption = "Select: Extended"
        Case Else
            m_grid.MultiSelect = fmMultiSelectSingle
            m_btnMulti.Caption = "Select: Single"
    End Select
End Sub

Private Sub m_btnStress_Click()
    Dim t0 As Double: t0 = Timer
    PopulateSampleData 25000
    m_btnStress.Caption = Format$((Timer - t0) * 1000#, "0") & " ms!"
End Sub
