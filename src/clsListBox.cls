VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'' Class: ListBox
'' Description: Class replicating and enhancing a Microsoft ListBox control.
''  It is capable of modifying background color or font for each individual
''      item in the list. Also able to add color blocks instead of text blocks.
''  To create a color block the value passed to the AddItem of List must be of
''      Long data type.
''  Only a part of Microsoft ListBox properties and methods are replicated. See
''      below.
''  This class is actually a Frame control holding multiple other controls.
''Changes=======================================================================
'' Date          Programmer       Version     Change
'' -----------------------------------------------------------------------------
'' XX/01/2015    Cristian Buse    1.0.0       Written
''==============================================================================
'
'Properties that Ms ListBoxes have but this class doesn't (add if needed):
'   Cancel (used for events),
'   Column, ColumnHeads, ControlSource,
'   ControlTipText, Default, HelpContextID,
'   IMEMode, IntegralHeight (for now the list box will not resize),
'   LayoutEffect (related with Move Sub), ListStyle (currently acts like Plain),
'   MatchEntry, Name (no need for name as all references will go to object),
'   Object, RowSource, RowSourceType, TopIndex.

'Methods that Microsoft ListBoxes have but this class doesn't (add if needed):
'   ZOrder (cannot be implemented as Frames do not have ZOrder),
'   Move, SetFocus.

'Events that Microsoft ListBoxes have but this class doesn't (add if needed):
'   AfterUpdate, BeforeDragOver, BeforeDropOrPaste, BeforeUpdate, Enter, Exit,
'   KeyPress, MouseDown, MouseMove, MouseUp.

'You can change font and colors for each item from in the list individually
'   (no matter the row or column). For this use Item(row, column) property,
'   which will return the item so you can change it.
'   Use this to set only an individual item (example item on row 2 column 5
'       item(2,5).backColor = ...).
'   To set them all at once use this class properties and methods.
'When you use the border, font or color property directly on whole class, then
'   all members will adopt the setting.

Option Explicit

Private Const STR_LISTBOX_LABEL_FOR_HEIGHT = "transparentLabelJustToGetHeightOnFontChange"
Private Const STR_TESTING_HEIGHT = "Testing"
Private Const STR_INITIAL_PATH_FOR_CUSTOM_MOUSE_ICON = "C:\Windows\Cursors"

'Default listBox members
Private m_backColor As Long
Private m_borderColor As Long
Private m_borderStyle As fmBorderStyle
Private m_boundColumn As Byte
Private m_columnCount As Byte
Private m_columnWidths As Collection
Private m_enabled As Boolean
Private WithEvents m_font As clsListBoxFont
Attribute m_font.VB_VarHelpID = -1
Private m_foreColor As Long
Private m_height As Single
Private m_left As Single
Private m_listCount As Integer
Private m_locked As Boolean
Private m_mouseIcon As Object
Private m_mousePointer As fmMousePointer
Private m_multiSelect As fmMultiSelect
Private m_oldHeight As Single
Private m_oldLeft As Single
Private m_oldTop As Single
Private m_oldWidth As Single
Private m_specialEffect As fmSpecialEffect
Private m_tabIndex As Integer
Private m_tabStop As Boolean
Private m_tag As String
Private m_textAlign As fmTextAlign
Private m_textColumn As Integer
Private m_top As Single
Private m_visible As Boolean
Private m_width As Single

'Additional members
Private m_rowHeight As Single
Private m_activeIndex As Integer
Private m_shiftIndex As Integer
Private WithEvents m_objParent As MSForms.Frame
Attribute m_objParent.VB_VarHelpID = -1
Private m_objLabelForHeight As MSForms.Label
Private m_collListRows As Collection
Private m_leftOffset As Single
Private m_PixelsToPointsRatio As Single

Public Event Click()
Public Event Change()
Public Event KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
Public Event KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

#If Mac Then
    'Out of luck
#ElseIf VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hDC As LongPtr) As Long
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
    Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hDC As Long) As Long
#End If

Private Const LOGPIXELSX As Long = 88
Private Const KEY_MASK As Integer = &HFF80 ' decimal -128

Private Function IsShiftKeyDown() As Boolean
    #If Mac Then
    #Else
        IsShiftKeyDown = CBool(GetKeyState(vbKeyShift) And KEY_MASK)
    #End If
End Function
Private Function IsCtrlKeyDown() As Boolean
    #If Mac Then
    #Else
        IsCtrlKeyDown = CBool(GetKeyState(vbKeyControl) And KEY_MASK)
    #End If
End Function

'Get pixels per inch ratio (PPI) of monitor
Private Function GetPPI() As Long
    #If Mac Then
        GetPPI = 96 'default to 96 (the most common PPI)
    #Else
        #If VBA7 Then
            Dim hdcScreen As LongPtr
            Dim iDPI As LongPtr
        #Else
            Dim hdcScreen As Long
            Dim iDPI As Long
        #End If
        '
        iDPI = -1
        hdcScreen = GetDC(0) 'GetDC retrieves the DC for the entire screen
        If (hdcScreen) Then
            iDPI = GetDeviceCaps(hdcScreen, LOGPIXELSX)
            ReleaseDC 0, hdcScreen
        End If
        If iDPI > 0 Then
            GetPPI = CLng(iDPI)
        Else
            GetPPI = 96 'default to 96 (the most common PPI)
        End If
    #End If
End Function

Public Function PixelsToPointsRatio() As Single
    '72pt is 0.996264 inch approx 1 inch
    'PPI is how many pixels the monitor has per inch
    If m_PixelsToPointsRatio <> 0 Then
        PixelsToPointsRatio = m_PixelsToPointsRatio
    Else
        m_PixelsToPointsRatio = 72 / GetPPI 'Could use Application.InchesToPoints(1) instead of 72
        PixelsToPointsRatio = m_PixelsToPointsRatio
    End If
End Function

'Class Initialize Event
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
Private Sub Class_Initialize()
    m_backColor = vbWindowBackground
    m_borderColor = vbWindowFrame
    m_borderStyle = fmBorderStyleNone
    m_boundColumn = 1
    m_columnCount = 1
    Set m_columnWidths = New Collection
    m_enabled = True
    Set m_font = New clsListBoxFont
    m_foreColor = vbMenuText
    m_height = 99
    m_left = 0
    'Set m_mouseIcon = Nothing
    m_mousePointer = fmMousePointerDefault
    m_multiSelect = fmMultiSelectSingle
    m_oldHeight = -1
    m_oldLeft = -1
    m_oldTop = -1
    m_oldWidth = -1
    m_specialEffect = fmSpecialEffectSunken
    m_tabIndex = 0
    m_tabStop = True
    m_tag = "0"
    m_textAlign = fmTextAlignLeft
    m_textColumn = -1
    m_top = 0
    m_visible = True
    m_width = 201
    Set m_collListRows = New Collection
    m_activeIndex = 0
    m_shiftIndex = 0
    m_rowHeight = 9.75
    m_leftOffset = 6
    m_PixelsToPointsRatio = 0
End Sub
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

'Class Termination. Set all subObjects to nothing
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
Private Sub Class_Terminate()
    Set m_collListRows = Nothing
    Set m_objLabelForHeight = Nothing
    Set m_font = Nothing
    Set m_columnWidths = Nothing
    Set m_mouseIcon = Nothing
End Sub
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

'Terminate parent objects (if the parent obj sets the child to Nothing and the
'   child has a reference to the Parent, then the child's Class_Terminate event
'   does not fire!). Must first call this Procedure from Parent!
'-------------------------------------------------------------------------------
Public Sub TerminateParentObjects()
    Dim objRow As clsListBoxRow
    '
    For Each objRow In m_collListRows
        Call objRow.TerminateParentObjects
    Next objRow
    Me.Clear
    Set m_objParent = Nothing
End Sub
'-------------------------------------------------------------------------------

'Add row to List Holder
'-------------------------------------------------------------------------------
Public Sub AddItem(ByVal textOrColorForBlock As Variant)
    Dim objListRow As clsListBoxRow
    Dim varValue As Variant
    
    'Store listbox value (to trigger the change event if value will change)
    varValue = Me.Value
    
    Set objListRow = New clsListBoxRow
    With objListRow
        .index = m_collListRows.Count + 1
        .Add Me, m_objParent, textOrColorForBlock
    End With
    m_collListRows.Add objListRow
'    Call ScrollBarsRefreshVertical
'    Call ScrollBarsRefreshHorizontal
    
    'Trigger change event if listBox Value has changed
    If varValue <> Me.Value Then
        RaiseEvent Change
    End If
End Sub
'-------------------------------------------------------------------------------

'Auto Widths
'-------------------------------------------------------------------------------
Public Sub AutoWidths()
    Dim i As Byte
    Dim strWidths As String
    Dim sngColWidth As Single
    '
    sngColWidth = (m_objParent.InsideWidth - m_leftOffset) / m_columnCount
    strWidths = sngColWidth
    For i = 2 To m_columnCount
        strWidths = strWidths & ";" & sngColWidth
    Next i
    '
    Me.ColumnWidths = strWidths
End Sub
'-------------------------------------------------------------------------------

'BackColor property
'===============================================================================
Public Property Get BackColor() As Long
    BackColor = m_backColor
End Property
Public Property Let BackColor(ByVal bkColor As Long)
    Dim i As Integer
    
    m_backColor = bkColor
    m_objParent.BackColor = m_backColor
    If m_collListRows.Count > 0 Then
        For i = 1 To m_collListRows.Count
            m_collListRows.Item(i).BackColor = m_backColor
        Next i
    End If
End Property
'===============================================================================

'BorderColor property
'===============================================================================
Public Property Get borderColor() As Long
    borderColor = m_borderColor
End Property
Public Property Let borderColor(ByVal bdColor As Long)
    m_borderColor = bdColor
    m_objParent.borderColor = m_borderColor
End Property
'===============================================================================

'BorderStyle property
'===============================================================================
Public Property Get BorderStyle() As fmBorderStyle
    BorderStyle = m_borderStyle
End Property
Public Property Let BorderStyle(ByVal bdStyle As fmBorderStyle)
    m_borderStyle = bdStyle
    m_objParent.BorderStyle = m_borderStyle
End Property
'===============================================================================

'BoundColumn property. This affects Value property because Value is
'   on the active row and boundColumn column
'===============================================================================
Public Property Get BoundColumn() As Byte
    BoundColumn = m_boundColumn
End Property
Public Property Let BoundColumn(ByVal bColumn As Byte)
    m_boundColumn = bColumn
End Property
'===============================================================================

'Clear the contents of clsListBox's rows
'-------------------------------------------------------------------------------
Public Sub Clear()
    Dim tempControl As Control
    '
    For Each tempControl In m_objParent.Controls
        m_objParent.Controls.Remove tempControl.Name
    Next tempControl
    m_objParent.ScrollTop = 0
    m_objParent.ScrollLeft = 0
    Set m_collListRows = New Collection
    Me.Tag = "0"
    m_activeIndex = 0
    m_shiftIndex = 0
End Sub
'-------------------------------------------------------------------------------

'ColumnCount property
'===============================================================================
Public Property Get ColumnCount() As Byte
    ColumnCount = m_columnCount
End Property
Public Property Let ColumnCount(ByVal colCount As Byte)
    If colCount = 0 Then colCount = 1
    m_columnCount = colCount
End Property
'===============================================================================

'ColumnWidth and ColumnWidths properties
'===============================================================================
Public Property Get ColumnWidth(ByVal colIndex As Integer) As Single
    If m_columnWidths.Count = 0 Then Call AutoWidths
    If colIndex <= m_columnCount Then
        ColumnWidth = m_columnWidths.Item(colIndex)
    Else
        ColumnWidth = 0
    End If
End Property
Public Property Let ColumnWidths(ByVal colWidths As String)
    Dim strSeparator As String
    '
    'Check for ";" or "," separators
    If InStr(colWidths, ";") > 0 Then
        strSeparator = ";"
    ElseIf InStr(colWidths, ",") > 0 Then
        strSeparator = ","
    ElseIf IsNumeric(colWidths) Then
        'clear old widths
        If m_columnWidths.Count > 0 Then
            Set m_columnWidths = New Collection
        End If
        ColumnWidths = CSng(colWidths)
        m_columnWidths.Add CSng(colWidths)
        Exit Property
    Else
        Debug.Print "Wrong input. Old widths remain!"
        Exit Property
    End If
    '
    'If code reached this line then separator was found
    Dim tempArr() As String
    Dim tempCollection As Collection
    Dim blnAllValuesOk As Boolean
    Dim i As Integer
    
    blnAllValuesOk = True
    tempArr = Split(colWidths, strSeparator)
    Set tempCollection = New Collection
    For i = LBound(tempArr) To UBound(tempArr)
        If IsNumeric(tempArr(i)) Then
            If CSng(tempArr(i)) > 0 Then
                tempCollection.Add CSng(tempArr(i))
            Else
                blnAllValuesOk = False
                Set tempCollection = Nothing
                Exit For
            End If
        Else
            blnAllValuesOk = False
            Set tempCollection = Nothing
            Exit For
        End If
    Next i
    If blnAllValuesOk Then
        Set m_columnWidths = tempCollection
        If m_collListRows.Count > 0 Then
            For i = 1 To m_collListRows.Count
                m_collListRows(i).SetNewColumnWidths
            Next i
            Call ScrollBarsRefreshHorizontal
        End If
    Else
        Debug.Print "Wrong input. Old widths remain!"
    End If
End Property
'===============================================================================

'ColumnWidthsSum (internal use)
'-------------------------------------------------------------------------------
Private Function ColumnWidthsSum() As Single
    Dim i As Byte
    Dim sngSum As Single
    '
    For i = 1 To m_columnWidths.Count
        sngSum = sngSum + m_columnWidths(i)
    Next i
    ColumnWidthsSum = sngSum + m_leftOffset
End Function
'-------------------------------------------------------------------------------

'Enabled property
'===============================================================================
Public Property Get Enabled() As Boolean
    Enabled = m_enabled
End Property
Public Property Let Enabled(ByVal enbled As Boolean)
    m_enabled = enbled
    m_objParent.Enabled = m_enabled
End Property
'===============================================================================

'Font property (Get only as Font class will call m_FontHasChanged Sub)
'===============================================================================
Public Property Get Font() As clsListBoxFont
    Set Font = m_font
End Property
'===============================================================================

'ForeColor property
'===============================================================================
Public Property Get ForeColor() As Long
    ForeColor = m_foreColor
End Property
Public Property Let ForeColor(ByVal forColor As Long)
    Dim i As Integer
    '
    m_foreColor = forColor
    m_objParent.ForeColor = m_foreColor
    If m_collListRows.Count > 0 Then
        For i = 1 To m_collListRows.Count
            m_collListRows.Item(i).ForeColor = m_foreColor
        Next i
    End If
End Property
'===============================================================================

'Has Selections
'-------------------------------------------------------------------------------
Public Function HasSelections() As Boolean
    If m_collListRows.Count > 0 Then
        Dim i As Long
        '
        For i = 1 To m_collListRows.Count
            If m_collListRows(i).IsHighlighted Then
                HasSelections = True
                Exit Function
            End If
        Next i
    End If
End Function
'-------------------------------------------------------------------------------

'Height property
'===============================================================================
Public Property Get Height() As Single
    Height = m_height
End Property
Public Property Let Height(ByVal sngHeight As Single)
    m_oldHeight = m_height
    m_height = RoundPoints(sngHeight)
    m_objParent.Height = m_height
    Call ScrollBarsRefreshVertical
End Property
'===============================================================================

'Left property
'===============================================================================
Public Property Get Left() As Single
    Left = m_left
End Property
Public Property Let Left(ByVal sngLeft As Single)
    m_oldLeft = m_left
    m_left = RoundPoints(sngLeft)
    m_objParent.Left = m_left
End Property
'===============================================================================

'LeftOffset property
'===============================================================================
Public Property Get LeftOffset() As Single
    LeftOffset = m_leftOffset
End Property
Public Property Let LeftOffset(ByVal sngLeftOffset As Single)
    m_leftOffset = RoundPoints(sngLeftOffset)
    Dim i As Long
    If m_collListRows.Count > 0 Then
        For i = 1 To m_collListRows.Count
            m_collListRows(i).SetNewColumnWidths
        Next i
    End If
End Property
'===============================================================================

'Item property (Get only). Gets an item (label) and allows settings directly
'   on label object. For example you can set the border for one particular item (let's say cell)
'===============================================================================
Public Property Get Item(ByVal rowIndex As Integer, ByVal columnIndex As Integer) As MSForms.Label
    If m_collListRows.Count > rowIndex Then
        If m_collListRows(rowIndex + 1).elemCount > columnIndex Then
            Dim tempCollection As Collection
            Set tempCollection = m_collListRows(rowIndex + 1).ElementCollection
            Set Item = tempCollection.Item(columnIndex + 1)
            Set tempCollection = Nothing
        Else
            Debug.Print "There are only " & m_collListRows(rowIndex + 1).elemCount & " elements on row!", _
                vbCritical, "Invalid property"
        End If
    ElseIf m_collListRows.Count > 0 Then
        Debug.Print "There are only " & m_collListRows.Count & " rows!", vbCritical, "Invalid property"
    Else
        Debug.Print "There are no rows!", vbCritical, "Invalid property"
    End If
End Property
'===============================================================================

'List property
'===============================================================================
Public Property Get List( _
    Optional ByVal pvargIndex As Variant = Null _
    , Optional ByVal pvargColumn As Variant = Null _
) As Variant
    If m_collListRows.Count = 0 Then
        List = Null
        Exit Property
    End If
    '
    If Not IsNull(pvargIndex) Then
        If IsNumeric(pvargIndex) Then
            'Avoid overflow error
            On Error GoTo BadIndex
            pvargIndex = CInt(pvargIndex)
            On Error GoTo 0
            If pvargIndex < 0 Then GoTo BadIndex
            If m_collListRows.Count <= pvargIndex Then GoTo BadIndex
        Else
            GoTo BadIndex
        End If
    Else
        'Column should be null also
        If Not IsNull(pvargColumn) Then GoTo BadIndex
        '
        'Both row and column are null. Get array of values
        Dim arrValues() As Variant
        Dim bytColCount As Byte: bytColCount = Me.ColumnCount
        Dim i As Integer
        Dim j As Byte
        '
        ReDim arrValues(0 To m_collListRows.Count - 1, 0 To bytColCount - 1)
        For i = 0 To m_collListRows.Count - 1
            For j = 0 To bytColCount - 1
                '+1 because MS ListBoxes start numbering from row 0 and column 0
                arrValues(i, j) = m_collListRows(i + 1).List(j + 1)
            Next j
        Next i
        '
        List = arrValues
        Exit Property
    End If
    '
    'If code reached this line then we have a valid pvargIndex
    If IsNull(pvargColumn) Then
        pvargColumn = 0
    Else
        If IsNumeric(pvargColumn) Then
            'Avoid overflow error
            On Error GoTo BadColumn
            pvargColumn = CByte(pvargColumn)
            On Error GoTo 0
            If pvargColumn < -1 Then GoTo BadColumn
            If pvargColumn = -1 Then
                List = pvargIndex
                Exit Property
            End If
            'Uncomment line below to restrict adding beyond column count
            ' Make sure you do this for Let Property also
            'If Me.ColumnCount <= pvargColumn Then GoTo BadColumn
        Else
            GoTo BadColumn
        End If
    End If
    '
    'If code reached this line then we have a valid pvargIndex and pvargColumn
    '+1 because MS ListBoxes start numbering from row 0 and column 0
    List = m_collListRows(pvargIndex + 1).List(pvargColumn + 1)
Exit Property
BadIndex:
    Err.Clear
    Err.Raise 381, TypeName(Me), "Could not get the List property. " _
        & "Invalid property array index."
Exit Property
BadColumn:
    Err.Clear
    Err.Raise -2147024809, TypeName(Me), "Could not get the List property. " _
        & "Invalid argument (column)."
End Property
Public Property Let List( _
    Optional ByVal pvargIndex As Variant = Null _
    , Optional ByVal pvargColumn As Variant = Null _
    , ByVal Value As Variant _
)
    'Store Listbox Value property. If it changes then trigger Change() event
    Dim varTempValue As Variant: varTempValue = Me.Value
    Dim i As Integer
    Dim j As Integer
    '
    If Not IsNull(pvargIndex) Then
        If IsNumeric(pvargIndex) Then
            'Avoid overflow error
            On Error GoTo BadIndex
            pvargIndex = CInt(pvargIndex)
            On Error GoTo 0
            If pvargIndex < 0 Then GoTo BadIndex
            If m_collListRows.Count <= pvargIndex Then GoTo BadIndex
        Else
            GoTo BadIndex
        End If
    Else
        'Column should be null also
        If Not IsNull(pvargColumn) Then GoTo BadIndex
        '
        'Both row and column are null. Check if array
        If Not IsArray(Value) Then GoTo BadArray
        '
        'Check array dimensions
        Select Case GetArrayDimsCount(Value)
            Case 1
                Me.Clear
                For i = LBound(Value, 1) To UBound(Value, 1)
                    Me.AddItem Value(i)
                Next i
            Case 2
                'Make sure array starts at 0 index (for row and col)
                Dim intRowLowB As Integer: intRowLowB = LBound(Value, 1)
                Dim intColLowB As Integer: intColLowB = LBound(Value, 2)
                '
                Me.Clear
                For i = intRowLowB To UBound(Value, 1)
                    Me.AddItem Value(i, intColLowB)
                    For j = intColLowB + 1 To UBound(Value, 2)
                        Me.List(i - intRowLowB, j - intColLowB) = Value(i, j)
                    Next j
                Next i
            Case Else
                GoTo BadArray
        End Select
        '
        Exit Property
    End If
    '
    'If code reached this line then we have a valid pvargIndex
    If IsNull(pvargColumn) Then
        pvargColumn = 0
    Else
        If IsNumeric(pvargColumn) Then
            'Avoid overflow error
            On Error GoTo BadColumn
            pvargColumn = CByte(pvargColumn)
            On Error GoTo 0
            If pvargColumn < 0 Then GoTo BadColumn
            'Uncomment line below to restrict adding beyond column count
            ' Make sure you do this for Get Property also
            'If Me.ColumnCount <= pvargColumn Then GoTo BadColumn
        Else
            GoTo BadColumn
        End If
    End If
    '
    'If code reached this line then we have a valid pvargIndex and pvargColumn
    '+1 because MS ListBoxes start numbering from row 0 and column 0
    m_collListRows(pvargIndex + 1).List(pvargColumn + 1) = Value
    '
    If varTempValue <> Me.Value Then
        RaiseEvent Change
    End If
Exit Property
BadIndex:
    Err.Clear
    Err.Raise 381, TypeName(Me), "Could not set the List property. " _
        & "Invalid property array index."
Exit Property
BadColumn:
    Err.Clear
    Err.Raise -2147024809, TypeName(Me), "Could not set the List property. " _
        & "Invalid argument (column)."
Exit Property
BadArray:
    Err.Clear
    Err.Raise 381, TypeName(Me), "Could not set the List property. " _
        & "Invalid property array."
End Property

'*******************************************************************************
'Returns the Number of dimensions for an input array
'Returns 0 if array is uninitialized or input not an array
'Note that a zero-length array has 1 dimension! Ex. Array() bounds are (0 to -1)
'*******************************************************************************
Public Function GetArrayDimsCount(ByRef arr As Variant) As Long
    Const MAX_DIMENSION As Long = 60 'VB limit
    Dim dimension As Long
    Dim tempBound As Long
    '
    On Error GoTo FinalDimension
    For dimension = 1 To MAX_DIMENSION
        tempBound = LBound(arr, dimension)
    Next dimension
FinalDimension:
    GetArrayDimsCount = dimension - 1
End Function


'ListCount property (Get only). Counts the Number of rows
'===============================================================================
Public Property Get ListCount() As Integer
    ListCount = m_collListRows.Count
End Property
'===============================================================================

'ListIndex property (Get always and Let only when MultiSelect is fmMultiSelectSingle)
'===============================================================================
Public Property Get ListIndex() As Integer
    ListIndex = m_activeIndex - 1
End Property
Public Property Let ListIndex(ByVal lstIndex As Integer)
    If m_multiSelect = fmMultiSelectSingle Then
        If lstIndex + 1 <> m_activeIndex Then
            If m_activeIndex > 0 Then
                m_collListRows(m_activeIndex).UnHighlight
            End If
            m_activeIndex = lstIndex + 1
            If Not m_collListRows.Item(m_activeIndex).IsHighlighted Then
                Call m_collListRows.Item(m_activeIndex).Highlight
            End If
        End If
    End If
End Property
'===============================================================================

'Locked property (locks selection of rows. Check Click Event in row class)
'===============================================================================
Public Property Get Locked() As Boolean
    Locked = m_locked
End Property
Public Property Let Locked(ByVal bLocked As Boolean)
    m_locked = bLocked
End Property
'===============================================================================

'Event triggered when a property in the Font class has been changed
'%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
Private Sub m_font_Change()
    With m_objLabelForHeight
        .Font.Weight = m_font.Weight
        .Font.Charset = m_font.Charset
        .Font.Name = m_font.Name
        .Font.size = m_font.size
        'Font boolean values must be last (for example .Weight influences .Bold)
        .Font.Bold = m_font.Bold
        .Font.Italic = m_font.Italic
        .Font.Strikethrough = m_font.Striketrough
        .Font.Underline = m_font.Underline
    End With
    Dim ctrl As MSForms.Control
    Set ctrl = m_objLabelForHeight
    m_rowHeight = RoundPoints(ctrl.Height, roundNormal, axisY)
    m_ResizeRowsAndChangeFont
End Sub
'%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%

'KeyDown event on frame (listBox holder)
'%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
Private Sub m_objParent_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    RaiseEvent KeyDown(KeyCode, Shift)
    
    If IsShiftKeyDown Then
        If Me.SelectionCount = 1 Then
            m_shiftIndex = m_activeIndex 'used only in fmMultiSelectExtended
        End If
    End If
    
    If KeyCode = vbKeyDown Or KeyCode = vbKeyUp Then
        If m_activeIndex > 0 Then
            If KeyCode = vbKeyDown And m_activeIndex < m_collListRows.Count And Not m_locked Then
                Call Me.RowWasSelected(m_activeIndex + 1, False)
            ElseIf KeyCode = vbKeyUp And m_activeIndex > 1 And Not m_locked Then
                Call Me.RowWasSelected(m_activeIndex - 1, False)
            End If
        End If
    End If
End Sub
'%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%

'KeyUp event on frame (listBox holder)
'%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
Private Sub m_objParent_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    RaiseEvent KeyUp(KeyCode, Shift)
End Sub
'%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%

'Resize all rows and elements based on new Font settings
'-------------------------------------------------------------------------------
Private Sub m_ResizeRowsAndChangeFont()
    Dim i As Integer
    
    If m_collListRows.Count > 0 Then
        For i = 1 To m_collListRows.Count
            Call m_collListRows.Item(i).ResizeRowAndChangeFont
        Next i
        'we call this with Me.Tag and not m_tag because on the Let property of Tag it will also handle
        '   scrollbar
        Me.Tag = CStr(m_rowHeight * m_collListRows.Count)
    End If
End Sub
'-------------------------------------------------------------------------------

'MouseIcon property
'===============================================================================
Public Property Get MouseIcon() As Object
    MouseIcon = m_mouseIcon
End Property
Public Property Let MouseIcon(ByVal mousIcon As Object)
    Set m_mouseIcon = mousIcon
    On Error GoTo ErrorHandler
    m_objParent.MouseIcon = m_mouseIcon
Exit Property
ErrorHandler:
    Err.Clear
End Property
'===============================================================================

'MousePointer property
'===============================================================================
Public Property Get MousePointer() As fmMousePointer
    MousePointer = m_mousePointer
End Property
Public Property Let MousePointer(ByVal mousPointer As fmMousePointer)
    m_mousePointer = mousPointer
    If m_mousePointer = fmMousePointerCustom Then
        'if no mouse icon was predefined for customPointer then get one via Dialog
        If m_mouseIcon Is Nothing Then
            With Application.FileDialog(msoFileDialogFilePicker)
                .AllowMultiSelect = False
                .ButtonName = "Open"
                .title = "Open Picture"
                .filters.Clear
                .filters.Add "Bitmaps", "*.bmp;*.dib"
                .filters.Add "GIF Images", "*.gif"
                .filters.Add "JPEG Images", "*.jpg"
                .filters.Add "Metafiles", "*.wmf;*.emf"
                .filters.Add "Icons", "*.ico;*.cur"
                .filters.Add "All Files", "*.*"
                .InitialFileName = STR_INITIAL_PATH_FOR_CUSTOM_MOUSE_ICON
                .FilterIndex = 5
                .Show
                If .SelectedItems.Count = 0 Then
                    'nothing was selected, cancel was pressed
                    Exit Property
                End If
                On Error GoTo ErrorHandler
                m_objParent.MouseIcon = LoadPicture(.SelectedItems(1))
            End With
        End If
    End If
    m_objParent.MousePointer = mousPointer
Exit Property
ErrorHandler:
    Err.Clear
End Property
'===============================================================================

'MultiSelect property
'===============================================================================
Public Property Get MultiSelect() As fmMultiSelect
    MultiSelect = m_multiSelect
End Property
Public Property Let MultiSelect(ByVal mltiSelect As fmMultiSelect)
    m_multiSelect = mltiSelect
End Property
'===============================================================================

'OldHeight property (Get only)
'===============================================================================
Public Property Get oldHeight() As Single
    oldHeight = m_oldHeight
End Property
'===============================================================================

'OldLeft property (Get only)
'===============================================================================
Public Property Get OldLeft() As Single
    OldLeft = m_oldLeft
End Property
'===============================================================================

'OldTop property (Get only)
'===============================================================================
Public Property Get OldTop() As Single
    OldTop = m_oldTop
End Property
'===============================================================================

'OldWidth property (Get only)
'===============================================================================
Public Property Get oldWidth() As Single
    oldWidth = m_oldWidth
End Property
'===============================================================================

'Parent property (Parent for this class)
'===============================================================================
Public Property Get Parent() As MSForms.Frame
    Set Parent = m_objParent
End Property
Public Property Let Parent(frm As MSForms.Frame)
    Set m_objParent = frm
    With m_objParent
        .Caption = vbNullString
        .Tag = m_tag
        .ScrollBars = fmScrollBarsNone
        .BackColor = m_backColor
        .ScrollHeight = 0
        m_borderColor = .borderColor
        m_borderStyle = .BorderStyle
        m_enabled = .Enabled
        m_foreColor = .ForeColor
        'Font
        m_font.EnableEvents = False
        m_font.Weight = .Font.Weight
        m_font.Charset = .Font.Charset
        m_font.Name = .Font.Name
        m_font.size = Round(.Font.size, 0)
        m_font.Bold = .Font.Bold
        m_font.Italic = .Font.Italic
        m_font.Underline = .Font.Underline
        m_font.Striketrough = .Font.Strikethrough
        m_font.EnableEvents = True
        m_specialEffect = .SpecialEffect
        m_left = .Left
        m_top = .Top
        m_height = .Height
        m_width = .Width
        m_visible = .Visible
    End With
    'This label will be resized at any font change to get the new row height (see m_FontHasChanged Sub)
    Set m_objLabelForHeight = GetTopParent(m_objParent).Controls.Add("Forms.Label.1", STR_LISTBOX_LABEL_FOR_HEIGHT, False)
    With m_objLabelForHeight
        .AutoSize = True
        .Caption = STR_TESTING_HEIGHT
        .Left = m_left
        .Top = m_top
        .WordWrap = False
    End With
    Call m_font_Change
End Property

Private Function GetTopParent(ByVal ctrl As Object) As Object
    Dim res As Object
    Dim p As Object
    '
    Set res = ctrl
    On Error Resume Next
    Do
        Set p = Nothing
        Set p = res.Parent
        If Not p Is Nothing Then Set res = p
    Loop Until p Is Nothing
    On Error GoTo 0
    Set GetTopParent = res
End Function

'Remove the contents of a row in clsListBox
'-------------------------------------------------------------------------------
Public Sub RemoveItem(ByVal rowIndex As Integer)
    Dim i As Integer
    Dim j As Integer
    
    If m_collListRows.Count > 0 Then
        If m_collListRows.Count >= rowIndex + 1 Then
            For i = 1 To m_collListRows.Count
                If i = rowIndex + 1 Then
                    m_collListRows.Item(i).Clear
                ElseIf i > rowIndex + 1 Then
                    m_collListRows.Item(i).MoveUpOneRow
                End If
            Next i
            'only now delete the object row from collection
            m_collListRows.Remove (rowIndex + 1)
            Me.Tag = CSng(Me.Tag) - m_rowHeight
            If m_activeIndex = rowIndex + 1 Then
                m_activeIndex = 0
            ElseIf m_activeIndex > rowIndex + 1 Then
                m_activeIndex = m_activeIndex - 1
            End If
        Else
            Debug.Print "There are only " & m_collListRows.Count & " rows"
        End If
    Else
        Debug.Print "There are no rows to remove"
    End If
End Sub
'-------------------------------------------------------------------------------

'RowHeight property (Get only). Add Let if required but remember to call
'   m_resizeRows and split the changeFont as now it is resizeRowsAndChangeFont
'===============================================================================
Public Property Get RowHeight() As Single
    RowHeight = m_rowHeight
End Property
'===============================================================================

'A Row Event Band was clicked or selected by arrow key press or Shift+Click selection in multiSelectExtended
'By using boolean rowWasClicked we know if it was mouseClick or ArrowKey (Down or Up) press
'-------------------------------------------------------------------------------
Public Sub RowWasSelected(ByVal rowIndex As Integer, ByVal rowWasClicked As Boolean)
    Dim i As Integer
    Dim sngTop As Single
    Dim sngBottom As Single
    '
    With m_objParent
        If .ScrollBars = fmScrollBarsVertical Or .ScrollBars = fmScrollBarsBoth Then
            sngTop = m_collListRows(rowIndex).Top
            If sngTop < .ScrollTop Then
                .ScrollTop = sngTop
            Else
                sngBottom = sngTop - m_objParent.InsideHeight + m_rowHeight
                If sngBottom > .ScrollTop Then .ScrollTop = sngBottom
            End If
        End If
    End With
    Select Case m_multiSelect
        Case fmMultiSelectSingle
            'Ignore Shift and Ctrl keys completely
            If m_activeIndex <> rowIndex Then
                If m_activeIndex > 0 Then
                    m_collListRows.Item(m_activeIndex).UnHighlight
                    m_collListRows.Item(m_activeIndex).UnFrameBorder
                End If
                m_activeIndex = rowIndex
                If Not m_collListRows.Item(m_activeIndex).IsHighlighted Then
                    Call m_collListRows.Item(m_activeIndex).Highlight
                    Call m_collListRows.Item(m_activeIndex).FrameBorder
                End If
                RaiseEvent Change
            End If
        Case fmMultiSelectMulti
            'Select or unSelect a single row by click (or just move frameBorder by arrow keys)
            If m_activeIndex <> rowIndex Then
                If m_activeIndex > 0 Then
                    Call m_collListRows.Item(m_activeIndex).UnFrameBorder
                End If
                m_activeIndex = rowIndex
                If rowWasClicked Then
                    If Not m_collListRows.Item(m_activeIndex).IsHighlighted Then
                        Call m_collListRows.Item(m_activeIndex).Highlight
                    Else
                        Call m_collListRows.Item(m_activeIndex).UnHighlight
                    End If
                End If
                Call m_collListRows.Item(m_activeIndex).FrameBorder
            Else
                If Not m_collListRows.Item(m_activeIndex).IsHighlighted Then
                    Call m_collListRows.Item(m_activeIndex).Highlight
                Else
                    Call m_collListRows.Item(m_activeIndex).UnHighlight
                End If
                Call m_collListRows.Item(m_activeIndex).FrameBorder
            End If
            RaiseEvent Change
        Case fmMultiSelectExtended
            'Allows for multiple selection using shiftKey (or mouse down which is not implemented)
            If m_activeIndex <> rowIndex Then
                If IsShiftKeyDown Then
                    If IsCtrlKeyDown And rowWasClicked And m_collListRows.Item(rowIndex).IsHighlighted Then
                        'If the click goes to one of the already selected rows then it unHighlightes
                        '   that row and adds frameBorder
                        'If the click is on an unselected row than that is handled on the Else brach
                        '   because indeed it acts like only shiftKey is Hold
                        Call m_collListRows.Item(m_activeIndex).UnFrameBorder
                        m_activeIndex = rowIndex
                        Call m_collListRows.Item(m_activeIndex).UnHighlight
                        Call m_collListRows.Item(m_activeIndex).FrameBorder
                    Else
                        'Even if ctrlKey is down but arrow key was pressed instead of mouse click it's like
                        '   ctrlKey is Up and MS listBox behaves like only shiftKey is down
                        Dim smallerIndex As Integer
                        Dim largerIndex As Integer
                        
                        If m_shiftIndex > rowIndex Then
                            smallerIndex = rowIndex
                            largerIndex = m_shiftIndex
                        Else
                            largerIndex = rowIndex
                            If m_shiftIndex > 0 Then
                                smallerIndex = m_shiftIndex
                            Else
                                smallerIndex = rowIndex
                            End If
                        End If
                        If m_activeIndex > 0 Then
                            Call m_collListRows.Item(m_activeIndex).UnFrameBorder
                        End If
                        For i = 1 To m_collListRows.Count
                            If i >= smallerIndex And i <= largerIndex Then
                                If Not m_collListRows.Item(i).IsHighlighted Then
                                    Call m_collListRows.Item(i).Highlight
                                End If
                            Else
                                If m_collListRows.Item(i).IsHighlighted Then
                                    Call m_collListRows.Item(i).UnHighlight
                                End If
                            End If
                        Next i
                        m_activeIndex = rowIndex
                        Call m_collListRows.Item(m_activeIndex).FrameBorder
                    End If
                Else
                    'When ctrlKey is down it behaves almost like fmMultiSelectMulti list or when ctrlKey is
                    '   not down then it behaves almost like a fmMultiSelectSingle list
                    If IsCtrlKeyDown Then
                        If m_activeIndex > 0 Then
                            Call m_collListRows.Item(m_activeIndex).UnFrameBorder
                        End If
                        m_activeIndex = rowIndex
                        If rowWasClicked Then
                            If Not m_collListRows.Item(m_activeIndex).IsHighlighted Then
                                Call m_collListRows.Item(m_activeIndex).Highlight
                            Else
                                Call m_collListRows.Item(m_activeIndex).UnHighlight
                            End If
                        Else
                            For i = 1 To m_collListRows.Count
                                If i = m_activeIndex Then
                                    If Not m_collListRows.Item(i).IsHighlighted Then
                                        Call m_collListRows.Item(i).Highlight
                                    End If
                                Else
                                    If m_collListRows.Item(i).IsHighlighted Then
                                        Call m_collListRows.Item(i).UnHighlight
                                    End If
                                End If
                            Next i
                        End If
                        Call m_collListRows.Item(m_activeIndex).FrameBorder
                    Else
                        If m_activeIndex > 0 Then
                            m_collListRows.Item(m_activeIndex).UnHighlight
                            m_collListRows.Item(m_activeIndex).UnFrameBorder
                        End If
                        m_activeIndex = rowIndex
                        If Not m_collListRows.Item(m_activeIndex).IsHighlighted Then
                            Call m_collListRows.Item(m_activeIndex).Highlight
                        End If
                        Call m_collListRows.Item(m_activeIndex).FrameBorder
                        For i = 1 To m_collListRows.Count
                            If i <> m_activeIndex Then
                                If m_collListRows.Item(i).IsHighlighted Then
                                    Call m_collListRows.Item(i).UnHighlight
                                End If
                            End If
                        Next i
                    End If
                End If
            Else
                If IsCtrlKeyDown Then
                    If Not m_collListRows.Item(m_activeIndex).IsHighlighted Then
                        Call m_collListRows.Item(m_activeIndex).Highlight
                    Else
                        Call m_collListRows.Item(m_activeIndex).UnHighlight
                    End If
                    Call m_collListRows.Item(m_activeIndex).FrameBorder
                    'There is one more behavior when also shiftKeyIsDown but it is not implemented.
                    'ArrowKeys are out of the question. On this Else branch it is certain that
                    '   the mouse click was on the same activeRow
                    'So, the behavior:
                    ' Let's assume row 5 is selected and we just click it (we know that Shift and Ctrl are Down)
                    ' At first click (on row 5) it selects row 6 (so we have row 5 and row 6 now selected)
                    ' At second click (on row 5) it selects row 4 but deselects row 5 (so row 4 and 6 are selected)
                    ' At third click (on row 5) it comes back to just row 5 being selected
                    'There seems to be no need for this
                Else
                    If Not m_collListRows.Item(m_activeIndex).IsHighlighted Then
                        Call m_collListRows.Item(m_activeIndex).Highlight
                    End If
                    If Not IsShiftKeyDown Then
                        For i = 1 To m_collListRows.Count
                            If i <> m_activeIndex Then
                                If m_collListRows.Item(i).IsHighlighted Then
                                    Call m_collListRows.Item(i).UnHighlight
                                End If
                            End If
                        Next i
                    End If
                End If
            End If
            RaiseEvent Change
    End Select
    If rowWasClicked Then RaiseEvent Click
End Sub
'-------------------------------------------------------------------------------

'ScrollBarsRefreshHorizontal
'-------------------------------------------------------------------------------
Private Sub ScrollBarsRefreshHorizontal()
    Dim sngColWidths As Single: sngColWidths = ColumnWidthsSum
    With m_objParent
        If m_objParent.InsideWidth - m_leftOffset < sngColWidths Then
            Select Case .ScrollBars
                Case fmScrollBarsBoth
                    'Do nothing
                Case fmScrollBarsHorizontal
                    'Do nothing
                Case fmScrollBarsNone
                    .ScrollBars = fmScrollBarsHorizontal
                    Call ScrollBarsRefreshVertical
                Case fmScrollBarsVertical
                    .ScrollBars = fmScrollBarsBoth
            End Select
            .ScrollWidth = sngColWidths
        Else
            Select Case .ScrollBars
                Case fmScrollBarsBoth
                    .ScrollBars = fmScrollBarsVertical
                    Call ScrollBarsRefreshVertical
                Case fmScrollBarsHorizontal
                    .ScrollBars = fmScrollBarsNone
                Case fmScrollBarsNone
                    'Do nothing
                Case fmScrollBarsVertical
                    'Do nothing
            End Select
        End If
    End With
End Sub
'-------------------------------------------------------------------------------

'ScrollBarsRefreshVertical
'-------------------------------------------------------------------------------
Private Sub ScrollBarsRefreshVertical()
    With m_objParent
        If m_objParent.InsideHeight < CDbl(m_tag) Then
            Select Case .ScrollBars
                Case fmScrollBarsBoth
                    'Do nothing
                Case fmScrollBarsHorizontal
                    .ScrollBars = fmScrollBarsBoth
                Case fmScrollBarsNone
                    .ScrollBars = fmScrollBarsVertical
                    Call ScrollBarsRefreshHorizontal
                Case fmScrollBarsVertical
                    'Do nothing
            End Select
            .ScrollHeight = CDbl(m_tag)
        Else
            Select Case .ScrollBars
                Case fmScrollBarsBoth
                    .ScrollBars = fmScrollBarsHorizontal
                    Call ScrollBarsRefreshHorizontal
                Case fmScrollBarsHorizontal
                    'Do nothing
                Case fmScrollBarsNone
                    'Do nothing
                Case fmScrollBarsVertical
                    .ScrollBars = fmScrollBarsNone
            End Select
        End If
    End With
End Sub
'-------------------------------------------------------------------------------

'Selected property
'===============================================================================
Public Property Get Selected(ByVal rowIndex As Integer) As Boolean
    Selected = m_collListRows.Item(rowIndex + 1).IsHighlighted
End Property
Public Property Let Selected(ByVal rowIndex As Integer, ByVal bool As Boolean)
    'Change behaviour by commenting/uncommenting the 2 SWITCH lines below
    'One must be commented and one uncommented
    '
    If m_locked Then Exit Property
    With m_collListRows.Item(rowIndex + 1)
        If m_activeIndex = rowIndex + 1 Then .UnFrameBorder 'SWITCH
        If .IsHighlighted <> bool Then
            If bool Then
                .Highlight
            Else
                .UnHighlight
                .UnFrameBorder
                'If m_activeIndex = rowIndex + 1 Then .FrameBorder 'SWITCH
            End If
            RaiseEvent Change
        End If
    End With
End Property
'===============================================================================

Public Sub SelectAll()
    Dim i As Integer
    '
    For i = 0 To m_collListRows.Count - 1
        If Not Me.Selected(i) Then Me.Selected(i) = True
    Next i
End Sub
Public Sub SelectNone()
    Dim i As Integer
    '
    For i = 0 To m_collListRows.Count - 1
        If Me.Selected(i) Then Me.Selected(i) = False
    Next i
End Sub

'SelectionCount (Get only)
'===============================================================================
Public Property Get SelectionCount() As Integer
    Dim i As Integer
    Dim counter As Integer
    '
    counter = 0
    If m_collListRows.Count > 0 Then
        For i = 0 To m_collListRows.Count - 1
            If Me.Selected(i) Then
                counter = counter + 1
            End If
        Next i
    End If
    SelectionCount = counter
End Property
'===============================================================================

'*******************************************************************************
'Returns a collection of selected values within a listbox
'*******************************************************************************
Public Function SelectedColl() As Collection
    Dim collResult As New Collection
    Dim i As Long
    '
    If m_collListRows.Count > 0 Then
        For i = 0 To m_collListRows.Count - 1
            If Me.Selected(i) Then
                collResult.Add Me.List(i)
            End If
        Next i
    End If
    Set SelectedColl = collResult
End Function

'*******************************************************************************
'Returns an Array of selected String values within a listbox
'*******************************************************************************
Public Function SelectedList() As String()
    Dim collSelected As Collection
    '
    Set collSelected = Me.SelectedColl()
    If collSelected.Count = 0 Then Exit Function
    '
    Dim i As Long
    Dim arrSelected() As String
    '
    ReDim arrSelected(0 To collSelected.Count - 1)
    For i = 1 To collSelected.Count
        arrSelected(i - 1) = collSelected(i)
    Next i
    '
    SelectedList = arrSelected
End Function

'SpecialEffect property
'===============================================================================
Public Property Get SpecialEffect() As fmSpecialEffect
    SpecialEffect = m_specialEffect
End Property
Public Property Let SpecialEffect(ByVal specialEfect As fmSpecialEffect)
    m_specialEffect = specialEfect
    m_objParent.SpecialEffect = m_specialEffect
End Property
'===============================================================================

'Swap rows
'-------------------------------------------------------------------------------
Public Sub SwapRows(ByVal intRow1Index As Integer, ByVal intRow2Index As Integer)
    If m_locked Then Exit Sub
    '
    If intRow1Index < 0 Or intRow1Index + 1 > m_collListRows.Count Then Exit Sub
    If intRow2Index < 0 Or intRow2Index + 1 > m_collListRows.Count Then Exit Sub
    If intRow1Index = intRow2Index Then Exit Sub
    If m_activeIndex = intRow1Index + 1 Then
        m_activeIndex = intRow2Index + 1
    ElseIf m_activeIndex = intRow2Index + 1 Then
        m_activeIndex = intRow1Index + 1
    End If
    '
    Dim objRow1 As clsListBoxRow
    Dim objRow2 As clsListBoxRow
    '
    Set objRow1 = m_collListRows(intRow1Index + 1)
    Set objRow2 = m_collListRows(intRow2Index + 1)
    '
    Call objRow1.SwapWithRow(objRow2)
    m_collListRows.Add objRow2, , intRow1Index + 1
    m_collListRows.Remove intRow1Index + 2
    m_collListRows.Add objRow1, , intRow2Index + 1
    m_collListRows.Remove intRow2Index + 2
End Sub
'-------------------------------------------------------------------------------

'TabIndex property
'===============================================================================
Public Property Get TabIndex() As Integer
    TabIndex = m_tabIndex
End Property
Public Property Let TabIndex(ByVal tbIndex As Integer)
    m_tabIndex = tbIndex
    m_objParent.TabIndex = m_tabIndex
End Property
'===============================================================================

'TabStop property
'===============================================================================
Public Property Get TabStop() As Boolean
    TabStop = m_tabStop
End Property
Public Property Let TabStop(ByVal tbStop As Boolean)
    m_tabStop = tbStop
    m_objParent.TabStop = m_tabStop
End Property
'===============================================================================

'Tag property
'===============================================================================
Public Property Get Tag() As String
    Tag = m_tag
End Property
Public Property Let Tag(ByVal strTag As String)
    m_tag = strTag
    m_objParent.Tag = m_tag
    Call ScrollBarsRefreshVertical
End Property
'===============================================================================

'Text property (Get only)
'===============================================================================
Public Property Get Text() As String
    If m_multiSelect = fmMultiSelectSingle Then
        If m_activeIndex > 0 Then
            If m_collListRows.Item(m_activeIndex).elemCount >= m_textColumn Then
                If m_textColumn > 0 Then
                    Text = m_collListRows.Item(m_activeIndex).List(m_textColumn)
                Else
                    Text = vbNullString
                End If
            Else
                Text = vbNullString
            End If
        Else
            Text = vbNullString
        End If
    Else
        Text = vbNullString
    End If
End Property
'===============================================================================

'TextAlign property
'===============================================================================
Public Property Get TextAlign() As fmTextAlign
    TextAlign = m_textAlign
End Property
Public Property Let TextAlign(ByVal txtAlign As fmTextAlign)
    If m_textAlign <> txtAlign Then
        m_textAlign = txtAlign
        If m_collListRows.Count > 0 Then
            Dim i As Integer
            For i = 1 To m_collListRows.Count
                m_collListRows.Item(i).TextAlign = m_textAlign
            Next i
        End If
    End If
End Property
'===============================================================================

'TextColumn Property
'===============================================================================
Public Property Get TextColumn() As Integer
    TextColumn = m_textColumn
End Property
Public Property Let TextColumn(ByVal txtColumn As Integer)
    m_textColumn = txtColumn
End Property
'===============================================================================

'Top property
'===============================================================================
Public Property Get Top() As Single
    Top = m_top
End Property
Public Property Let Top(ByVal sngTop As Single)
    m_oldTop = m_top
    m_top = PixelsToPoints(Round(PointsToPixels(sngTop), 0))
    m_objParent.Top = m_top
End Property
'===============================================================================

'Value property (Get only)
'===============================================================================
Public Property Get Value() As Variant
    If m_activeIndex > 0 Then
        If m_collListRows.Item(m_activeIndex).elemCount >= m_boundColumn Then
            If m_boundColumn > 0 Then
                Value = m_collListRows.Item(m_activeIndex).List(m_boundColumn)
            ElseIf m_boundColumn = 0 Then
                Value = m_activeIndex - 1 'the row index
            Else
                Value = Null
            End If
        Else
            Value = Null
        End If
    Else
        Value = Null
    End If
End Property
'===============================================================================

'Visible property
'===============================================================================
Public Property Get Visible() As Boolean
    Visible = m_visible
End Property
Public Property Let Visible(ByVal bVisible As Boolean)
    m_visible = bVisible
    m_objParent.Visible = m_visible
End Property
'===============================================================================

'Width property
'===============================================================================
Public Property Get Width() As Single
    Width = m_width
End Property
Public Property Let Width(ByVal sngWidth As Single)
    m_oldWidth = m_width
    m_width = PixelsToPoints(Round(PointsToPixels(sngWidth), 0))
    m_objParent.Width = m_width
End Property
'===============================================================================

Private Function PointsToPixels(ByVal dblPoints As Double) As Double
    PointsToPixels = dblPoints / PixelsToPointsRatio
End Function
Private Function PixelsToPoints(ByVal dblPixels As Double) As Double
    PixelsToPoints = dblPixels * PixelsToPointsRatio
End Function
