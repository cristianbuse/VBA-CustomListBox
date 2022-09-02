VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDemo 
   Caption         =   "Testing"
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7170
   OleObjectBlob   =   "frmDemo.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmDemo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents m_objListBox As clsListBox
Attribute m_objListBox.VB_VarHelpID = -1

Private Sub UserForm_Initialize()
    Dim i As Integer
    
    Set m_objListBox = New clsListBox
    With m_objListBox
        .Parent = Me.Frame1
        .ColumnCount = 5
        .ColumnWidths = "70; 100; 100; 60; 10"
        .Enabled = True
        .Font.Name = "Calibri"
        .Font.size = 12
        .Height = 260
        .Left = 5
        .MultiSelect = fmMultiSelectSingle
        .SpecialEffect = fmSpecialEffectEtched
        .TextAlign = fmTextAlignRight
        .TextColumn = 2
        .Top = 5
        .Visible = True
        .Width = 348
    End With
End Sub

Private Sub UserForm_Terminate()
    Set m_objListBox = Nothing
End Sub

Private Sub CommandButtonTest_Click()
    Dim i As Integer
    
    Select Case CommandButtonTest.Caption
        Case "Test 1: Add data (but skip item on row 4, column 2). Row and column numbering start from 0"
            For i = m_objListBox.ListCount To m_objListBox.ListCount + 10
                m_objListBox.AddItem "Cristian " & i
                m_objListBox.List(i, 1) = "Buse " & i
                If i <> 4 Then m_objListBox.List(i, 2) = "Age " & 26 + i
                m_objListBox.List(i, 3) = QBColor(i Mod 15)
            Next i
            CommandButtonTest.Caption = "Test 2: Add more data to check scrollBar"
        Case "Test 2: Add more data to check scrollBar"
            For i = m_objListBox.ListCount To m_objListBox.ListCount + 10
                m_objListBox.AddItem "Cristian " & i
                m_objListBox.List(i, 1) = "Buse " & i
                If i <> 4 Then m_objListBox.List(i, 2) = "Age " & 26 + i
                m_objListBox.List(i, 3) = QBColor(i Mod 15)
            Next i
            CommandButtonTest.Caption = "Test 3: Change backgroud"
        Case "Test 3: Change backgroud"
            m_objListBox.BackColor = QBColor(7)
            CommandButtonTest.Caption = "Test 4: Change border"
        Case "Test 4: Change border"
            m_objListBox.borderColor = QBColor(12)
            m_objListBox.BorderStyle = fmBorderStyleSingle
            CommandButtonTest.Caption = "Test 5: Display value. Please select a row first"
        Case "Test 5: Display value. Please select a row first"
            If m_objListBox.SelectionCount = 1 Then
                MsgBox "Value is: " & vbNewLine & m_objListBox.Value & vbNewLine & "Bound column is: " & _
                    m_objListBox.BoundColumn, vbInformation, "Value"
                m_objListBox.BoundColumn = 2
                MsgBox "Value is: " & vbNewLine & m_objListBox.Value & vbNewLine & "Bound column is: " & _
                    m_objListBox.BoundColumn, vbInformation, "Value"
                CommandButtonTest.Caption = "Test 6: Clear List"
            Else
                MsgBox "If you don't select a row you cannot test further!", vbCritical, "Select a row before click"
            End If
        Case "Test 6: Clear List"
            Call m_objListBox.Clear
            CommandButtonTest.Caption = "Test 7: Add data again for testing"
        Case "Test 7: Add data again for testing"
            For i = m_objListBox.ListCount To m_objListBox.ListCount + 25
                m_objListBox.AddItem "Cristian " & i
                m_objListBox.List(i, 1) = "Buse " & i
                m_objListBox.List(i, 2) = "Age " & 26 + i
                m_objListBox.List(i, 3) = QBColor(i Mod 15)
            Next i
            CommandButtonTest.Caption = "Test 8: Change column widths"
        Case "Test 8: Change column widths"
            m_objListBox.ColumnWidths = "60; 80; 80; 40; 10"
            CommandButtonTest.Caption = "Test 9: Disable listBox (no clicking, no scrolling)"
        Case "Test 9: Disable listBox (no clicking, no scrolling)"
            m_objListBox.Enabled = False
            CommandButtonTest.Caption = "Test 10: Enable back listBox"
        Case "Test 10: Enable back listBox"
            m_objListBox.Enabled = True
            CommandButtonTest.Caption = "Test 11: Change Font. This will resize rows also"
        Case "Test 11: Change Font. This will resize rows also"
            m_objListBox.Font.size = 16
            m_objListBox.Font.Bold = True
            CommandButtonTest.Caption = "Test 12: Change back Font"
        Case "Test 12: Change back Font"
            m_objListBox.Font.size = 12
            m_objListBox.Font.Bold = False
            CommandButtonTest.Caption = "Test 13: Change foreColor"
        Case "Test 13: Change foreColor"
            m_objListBox.ForeColor = QBColor(10)
            CommandButtonTest.Caption = "Test 14: Change height and change back foreColor"
        Case "Test 14: Change height and change back foreColor"
            m_objListBox.Height = 100
            m_objListBox.ForeColor = vbMenuText
            CommandButtonTest.Caption = "Test 15: Change left and change back height"
        Case "Test 15: Change left and change back height"
            m_objListBox.Left = 0
            m_objListBox.Height = 260
            CommandButtonTest.Caption = "Test 16: Change some individual Items"
        Case "Test 16: Change some individual Items"
            m_objListBox.Left = 5
            m_objListBox.Item(5, 2).BackColor = QBColor(14)
            m_objListBox.Item(7, 2).BorderStyle = fmBorderStyleSingle
            m_objListBox.Item(10, 0).BackColor = QBColor(10)
            m_objListBox.List(10, 3) = QBColor(14)
            CommandButtonTest.Caption = "Test 17: select row 2"
        Case "Test 17: select row 2"
            m_objListBox.ListIndex = 2
            CommandButtonTest.Caption = "Test 18: Lock listbox (disable selection but keep scroll)"
        Case "Test 18: Lock listbox (disable selection but keep scroll)"
            m_objListBox.Locked = True
            CommandButtonTest.Caption = "Test 19: Change mouse pointer and disable Lock"
        Case "Test 19: Change mouse pointer and disable Lock"
            m_objListBox.Locked = False
            m_objListBox.MousePointer = fmMousePointerCross
            CommandButtonTest.Caption = "Test 20: Change mouse icon with a custom one"
        Case "Test 20: Change mouse icon with a custom one"
            m_objListBox.MousePointer = fmMousePointerCustom
            CommandButtonTest.Caption = "Test 21: Change multiSelect property to MULTI." & _
                "Test clicking on rows and using arrow keys (down and up)"
        Case "Test 21: Change multiSelect property to MULTI." & _
                "Test clicking on rows and using arrow keys (down and up)"
            m_objListBox.MultiSelect = fmMultiSelectMulti
            CommandButtonTest.Caption = "Test 22: Change multiSelect property to EXTENDED." & _
                "Test clicking on rows and holding down SHIFT and/or CTRL keys"
        Case "Test 22: Change multiSelect property to EXTENDED." & _
                "Test clicking on rows and holding down SHIFT and/or CTRL keys"
            m_objListBox.MultiSelect = fmMultiSelectExtended
            CommandButtonTest.Caption = "Test 23: Remove row 7."
        Case "Test 23: Remove row 7."
            m_objListBox.RemoveItem (7)
            CommandButtonTest.Caption = "Test 24: See how many items are selected. Try selecting more rows first"
        Case "Test 24: See how many items are selected. Try selecting more rows first"
            MsgBox "Number of selected rows: " & m_objListBox.SelectionCount, vbInformation, "Selection"
            CommandButtonTest.Caption = "Test 25: Change specialEffect to Sunken"
        Case "Test 25: Change specialEffect to Sunken"
            m_objListBox.SpecialEffect = fmSpecialEffectSunken
            CommandButtonTest.Caption = "Test 26: See Text value (depends of TextColumn). Please select a row first." & _
                "Value and Text properties work only when multiSelect is Single. So we'll change that also."
        Case "Test 26: See Text value (depends of TextColumn). Please select a row first." & _
                "Value and Text properties work only when multiSelect is Single. So we'll change that also."
            If m_objListBox.SelectionCount = 1 Then
                m_objListBox.MultiSelect = fmMultiSelectSingle
                MsgBox "Text value is: " & vbNewLine & m_objListBox.Text & vbNewLine & "Text column is: " & _
                    m_objListBox.TextColumn, vbInformation, "Text"
                m_objListBox.TextColumn = 1
                MsgBox "Text value is: " & vbNewLine & m_objListBox.Text & vbNewLine & "Text column is: " & _
                    m_objListBox.TextColumn, vbInformation, "Text"
                CommandButtonTest.Caption = "Test 27: Text Align Left. This also aligns ColorBoxes"
            Else
                MsgBox "If you don't select a row you cannot test further!", vbCritical, "Select a row before click"
            End If
        Case "Test 27: Text Align Left. This also aligns ColorBoxes"
            m_objListBox.TextAlign = fmTextAlignLeft
            CommandButtonTest.Caption = "Test 28: Text Align Center. This also aligns ColorBoxes"
        Case "Test 28: Text Align Center. This also aligns ColorBoxes"
            m_objListBox.TextAlign = fmTextAlignCenter
            CommandButtonTest.Caption = "Test 29: Text Align Right. This also aligns ColorBoxes"
        Case "Test 29: Text Align Right. This also aligns ColorBoxes"
            m_objListBox.TextAlign = fmTextAlignRight
            CommandButtonTest.Caption = "Test 30: Change Top property"
        Case "Test 30: Change Top property"
            m_objListBox.Top = 0
            CommandButtonTest.Caption = "Test 31: Change Width property"
        Case "Test 31: Change Width property"
            m_objListBox.Width = 250
            CommandButtonTest.Caption = "Test 32: Change Visible property"
        Case "Test 32: Change Visible property"
            m_objListBox.Visible = False
            CommandButtonTest.Caption = "Exit"
        Case "Exit"
            Me.Hide
    End Select
End Sub


