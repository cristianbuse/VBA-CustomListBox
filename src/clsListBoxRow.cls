VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsListBoxRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'' Class: ListBoxRow
'' Description: Used with ListBox class
''Changes=======================================================================
'' Date             Programmer          Version       Change
'' -----------------------------------------------------------------------------
'' XX/01/2015       Cristian Buse       1.0.0         Written
''==============================================================================
'
Option Explicit
'
'Controls
Private Const STR_LABEL As String = "Forms.Label.1"
'
'Identifiers
Private Const STR_ROW_BAND As String = "labelRowBand"
Private Const STR_COLOR_BLOCK As String = "labelColorBlock"
Private Const STR_TEXT_BLOCK As String = "labelTextBlock"
Private Const STR_EVENT_BAND As String = "pictureEventBand"
'
'Separator
Private Const STR_RC_SEPARATOR As String = "_"
'
'Color block constants contained in an Enum
Private Enum EN_COLOR_BLOCK
    MINIMUM_WIDTH = 9.75
    OFFSET_TOP = 1.5
    OFFSET_BOTTOM = 1.5
    'These 2 constants depend on textAlign (can be left or right)
    OFFSET_LEFT_RIGHT_BIG = 6
    OFFSET_LEFT_RIGHT_SMALL = 1.5
End Enum
'
'Default label members
Private m_autoSize As Boolean
Private m_backColor As Long
Private m_borderColor As Long
Private m_enabled As Boolean
Private m_foreColor As Long
Private m_height As Single
Private m_left As Single
Private m_tag As String
Private m_textAlign As fmTextAlign
Private m_top As Single
Private m_width As Single
'
'Additional members
Private m_index As Integer
Private m_highlighted As Boolean
Private m_objHolder As MSForms.Frame
Private m_objParent As clsListBox
Private m_objRowBand As MSForms.Label
Private WithEvents m_objEventBand As MSForms.image 'Transparent & uppermost
Attribute m_objEventBand.VB_VarHelpID = -1
Private m_collRowElements As Collection
'
'Click event (triggered on the transparent EventBand object)
Public Event Click()

'Class Initialize Event
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
Private Sub Class_Initialize()
    m_autoSize = False
    m_backColor = vbWindowBackground
    m_borderColor = vbWindowFrame
    m_enabled = True
    m_foreColor = vbMenuText
    m_height = 15
    m_index = 0
    m_left = 0
    m_textAlign = fmTextAlignLeft
    m_top = 0
    Set m_collRowElements = New Collection
End Sub
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

'Class Termination. Set member objects to nothing
'   NOTE! This will not clean references to outside objects like a Parent Object
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
Private Sub Class_Terminate()
    Set m_objRowBand = Nothing
    Set m_objEventBand = Nothing
    Set m_collRowElements = Nothing
End Sub
'Terminate parent objects (if the parent obj sets the child to Nothing and the
'   child has a reference to the Parent, then the child's Class_Terminate event
'   does not fire!). Must first call this Procedure from Parent!
Public Sub TerminateParentObjects()
    Set m_objParent = Nothing
    Set m_objHolder = Nothing
End Sub
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

'Add row elements to Holder (frame).
'   Also set Parent Object, Holder Object, Back Label and Event Label
'-----------------------------------------------------------------------------
Public Sub Add(Parent As clsListBox, Holder As MSForms.Frame _
        , ByVal textOrColorForBlock As Variant)
    Set m_objParent = Parent
    Set m_objHolder = Holder
    '
    Call GetSettingsFromParent
    Call InitRowBands
    '
    Me.List(1) = textOrColorForBlock
End Sub
'-----------------------------------------------------------------------------

'BackColor property
'===============================================================================
Public Property Get BackColor() As Long
    BackColor = m_backColor
End Property
Public Property Let BackColor(ByVal lngBackColor As Long)
    Dim i As Integer
    '
    m_backColor = lngBackColor
    m_objRowBand.BackColor = m_backColor
    If Me.IsHighlighted Then
        Me.UnHighlight
        Me.UnFrameBorder
    End If
    If m_collRowElements.Count > 0 Then
        For i = 1 To m_collRowElements.Count
            'Make sure the control is not a COLOR_BLOCK
            If m_collRowElements.Item(i).Tag <> STR_COLOR_BLOCK Then
                m_collRowElements.Item(i).BackColor = m_backColor
            End If
        Next i
    End If
End Property
'===============================================================================

'Clear Row Sub
'-------------------------------------------------------------------------------
Public Sub Clear()
    Dim i As Integer
    '
    If m_collRowElements.Count > 0 Then
        For i = 1 To m_collRowElements.Count
            m_objHolder.Controls.Remove m_collRowElements.Item(i).Name
        Next i
        Set m_collRowElements = New Collection
    End If
    m_objHolder.Controls.Remove m_objEventBand.Name
    m_objHolder.Controls.Remove m_objRowBand.Name
End Sub
'-------------------------------------------------------------------------------

'ElemCount (Get only)
'===============================================================================
Public Property Get elemCount()
    elemCount = m_collRowElements.Count
End Property
'===============================================================================

'Get the row elements collection. Used for Parent property get Item
'===============================================================================
Public Property Get ElementCollection() As Collection
    Set ElementCollection = m_collRowElements
End Property
'===============================================================================

'Enabled property
'===============================================================================
Public Property Get Enabled() As Boolean
    Enabled = m_enabled
End Property
Public Property Let Enabled(ByVal bEnabled As Boolean)
    m_enabled = bEnabled
    m_objEventBand.Enabled = m_enabled
End Property
'===============================================================================

'Get the EventBand object
'===============================================================================
Public Property Get EventBand() As MSForms.image
    Set EventBand = m_objEventBand
End Property
'===============================================================================

'ForeColor property
'===============================================================================
Public Property Get ForeColor() As Long
    ForeColor = m_foreColor
End Property
Public Property Let ForeColor(ByVal lngForeColor As Long)
    Dim i As Integer
    '
    m_foreColor = lngForeColor
    If Me.IsHighlighted Then
        Me.UnHighlight
        Me.UnFrameBorder
    End If
    If m_collRowElements.Count > 0 Then
        For i = 1 To m_collRowElements.Count
            'Make sure the control is not a COLOR_BLOCK
            If m_collRowElements.Item(i).Tag <> STR_COLOR_BLOCK Then
                m_collRowElements.Item(i).ForeColor = m_foreColor
            End If
        Next i
    End If
End Property
'===============================================================================

'FrameBorder. Frame the row with a border
'-------------------------------------------------------------------------------
Public Sub FrameBorder()
    Dim i As Integer
    Dim objLabel As MSForms.Label
    '
    m_objRowBand.borderColor = RGB(130, 100, 100)
    m_objRowBand.BorderStyle = fmBorderStyleSingle
    If Not m_highlighted Then
        For i = 1 To m_collRowElements.Count
            Set objLabel = m_collRowElements(i)
            With objLabel
                Select Case .Tag
                    Case STR_COLOR_BLOCK
                        'Do nothing
                    Case STR_TEXT_BLOCK
                        .BackStyle = fmBackStyleTransparent
                    Case Else
                        'Do nothing
                End Select
            End With
        Next i
    End If
End Sub
'-------------------------------------------------------------------------------

'Get settings from Parent
'-------------------------------------------------------------------------------
Private Sub GetSettingsFromParent()
    m_backColor = m_objHolder.BackColor
    m_foreColor = m_objHolder.ForeColor
    m_height = m_objParent.RowHeight
    m_textAlign = m_objParent.TextAlign
    m_top = CSng(m_objHolder.Tag)
    m_width = m_objHolder.InsideWidth
End Sub
'-------------------------------------------------------------------------------

'Highlight the row
'-------------------------------------------------------------------------------
Public Sub Highlight()
    Dim i As Integer
    Dim objLabel As MSForms.Label
    '
    If Not m_highlighted Then
        m_objRowBand.BackColor = vbHighlight
        m_highlighted = True
        For i = 1 To m_collRowElements.Count
            Set objLabel = m_collRowElements(i)
            With objLabel
                Select Case .Tag
                    Case STR_COLOR_BLOCK
                        'Do nothing
                    Case STR_TEXT_BLOCK
                        .BackStyle = fmBackStyleTransparent
                        .ForeColor = vbWhite
                    Case Else
                        'Do nothing
                End Select
            End With
        Next i
    End If
End Sub
'-------------------------------------------------------------------------------

'Index property
'===============================================================================
Public Property Get index() As Integer
    index = m_index
End Property
Public Property Let index(ByVal intIndex As Integer)
    m_index = intIndex
End Property
'===============================================================================

'Init the Row Band and Event Band
'-------------------------------------------------------------------------------
Private Sub InitRowBands()
    Dim labelName As String
    '
    'The whole row label which will be highlighted
    labelName = STR_ROW_BAND & m_index
    Set m_objRowBand = m_objHolder.Controls.Add(STR_LABEL, labelName, True)
    With m_objRowBand
        .AutoSize = m_autoSize
        .BackColor = m_backColor
        .BackStyle = fmBackStyleOpaque
        .BorderStyle = fmBorderStyleNone
        .Caption = vbNullString
        .Enabled = True
        .Height = m_height
        .Left = 0
        .SpecialEffect = fmSpecialEffectFlat
        .Tag = STR_ROW_BAND
        .Top = m_top
        .Width = m_width
    End With
    '
    'The whole row label which will handle events
    labelName = STR_EVENT_BAND & m_index
    Set m_objEventBand = m_objHolder.Controls.Add("Forms.Image.1", labelName, True)
    With m_objEventBand
        .AutoSize = m_autoSize
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .Enabled = True
        .Height = m_height
        .Left = 0
        .SpecialEffect = fmSpecialEffectFlat
        .Tag = STR_EVENT_BAND
        .Top = m_top
        .Width = m_width
    End With
    '
    'Set the height of all rows (sum of all rows heigt) in holder
    m_objParent.Tag = CSng(m_objHolder.Tag) + m_height
End Sub
'-------------------------------------------------------------------------------

'IsHighlighted property (Get only)
'===============================================================================
Public Property Get IsHighlighted() As Boolean
    IsHighlighted = m_highlighted
End Property
'===============================================================================

'List property
'===============================================================================
Public Property Get List(ByVal intColIndex As Integer) As Variant
    If intColIndex > 0 And intColIndex <= m_collRowElements.Count Then
        With m_collRowElements.Item(intColIndex)
            Select Case .Tag
                Case STR_TEXT_BLOCK
                    List = .Caption
                Case STR_COLOR_BLOCK
                    List = .BackColor
                Case Else
                    'for the moment only text and color elements are available in row
            End Select
        End With
    Else
        List = Null
    End If
End Property
Public Property Let List(ByVal intColIndex As Integer _
        , ByVal textOrColorForBlock As Variant)
    Dim objTextBlock As MSForms.Label
    Dim objColorBlock As MSForms.Label
    Dim labelName As String
    Dim tempLeft As Single
    Dim tempWidth As Single
    Dim i As Integer
    '
    'intColIndex < 1 is handled in Parent class List property
    If intColIndex > m_collRowElements.Count + 1 Then
        For i = m_collRowElements.Count + 1 To intColIndex - 1
            Me.List(i) = vbNullString
        Next i
    End If
    '
    'Calculate left
    tempLeft = m_objParent.LeftOffset
    For i = 1 To intColIndex - 1
        tempLeft = tempLeft + m_objParent.ColumnWidth(i)
    Next i
    '
    'Add element
    If TypeName(textOrColorForBlock) = "String" Then        'We have a label with text
        labelName = STR_TEXT_BLOCK & m_index & STR_RC_SEPARATOR & intColIndex
        Set objTextBlock = m_objHolder.Controls.Add(STR_LABEL, labelName, True)
        With objTextBlock
            .AutoSize = m_autoSize
            .BackColor = m_backColor
            .BackStyle = fmBackStyleOpaque
            .BorderStyle = fmBorderStyleNone
            .Caption = textOrColorForBlock
            .Enabled = True
            'First dimensions then font
            .Height = m_height
            .Width = m_objParent.ColumnWidth(intColIndex)
            'Now font
            .Font.Weight = m_objParent.Font.Weight
            .Font.Charset = m_objParent.Font.Charset
            .Font.Name = m_objParent.Font.Name
            .Font.size = m_objParent.Font.size
            'Font boolean values must be last (for example .Weight influences .Bold)
            .Font.Bold = m_objParent.Font.Bold
            .Font.Italic = m_objParent.Font.Italic
            .Font.Strikethrough = m_objParent.Font.Striketrough
            .Font.Underline = m_objParent.Font.Underline
            .ForeColor = m_foreColor
            .Left = tempLeft
            .SpecialEffect = fmSpecialEffectFlat
            .TextAlign = m_textAlign
            .Tag = STR_TEXT_BLOCK
            .Top = m_top
            .WordWrap = False
        End With
        If m_collRowElements.Count >= intColIndex Then
            m_objHolder.Controls.Remove m_collRowElements.Item(intColIndex).Name
            m_collRowElements.Remove intColIndex
            If m_collRowElements.Count > 0 And intColIndex <= m_collRowElements.Count Then
                m_collRowElements.Add objTextBlock, , intColIndex
            Else
                m_collRowElements.Add objTextBlock
            End If
        Else
            m_collRowElements.Add objTextBlock
        End If
    ElseIf IsNumeric(textOrColorForBlock) Then              'we have a color block
        labelName = STR_COLOR_BLOCK & m_index & STR_RC_SEPARATOR & intColIndex
        Set objColorBlock = m_objHolder.Controls.Add(STR_LABEL, labelName, True)
        With objColorBlock
            .AutoSize = m_autoSize
            .BackColor = CDbl(textOrColorForBlock)
            .BackStyle = fmBackStyleOpaque
            .BorderStyle = fmBorderStyleNone
            .Caption = vbNullString
            .Enabled = True
            .Height = m_height - EN_COLOR_BLOCK.OFFSET_TOP - EN_COLOR_BLOCK.OFFSET_BOTTOM
            Select Case m_textAlign
                Case fmTextAlignCenter
                    .Left = tempLeft + (EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL + _
                        EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG) / 2
                Case fmTextAlignLeft
                    .Left = tempLeft + EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL
                Case fmTextAlignRight
                    .Left = tempLeft + EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG
            End Select
            .SpecialEffect = fmSpecialEffectEtched
            .Tag = STR_COLOR_BLOCK
            .Top = m_top + EN_COLOR_BLOCK.OFFSET_TOP
            tempWidth = m_objParent.ColumnWidth(intColIndex) - _
                EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG - _
                EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL
            If tempWidth >= EN_COLOR_BLOCK.MINIMUM_WIDTH Then
                .Width = tempWidth
            Else
                If .Left - tempLeft > EN_COLOR_BLOCK.MINIMUM_WIDTH Then
                    .Left = .Left - EN_COLOR_BLOCK.MINIMUM_WIDTH + tempWidth
                End If
                .Width = EN_COLOR_BLOCK.MINIMUM_WIDTH
            End If
        End With
        If m_collRowElements.Count >= intColIndex Then
            m_objHolder.Controls.Remove m_collRowElements.Item(intColIndex).Name
            m_collRowElements.Remove (intColIndex)
            If intColIndex <= m_collRowElements.Count Then
                m_collRowElements.Add objColorBlock, , intColIndex
            Else
                m_collRowElements.Add objColorBlock
            End If
        Else
            m_collRowElements.Add objColorBlock
        End If
    Else
        'Debug.Print "the received <textOrColorForBlock> parameter is not text and not color"
    End If
    'Bring Event Band to top
    m_objEventBand.ZOrder 0
    '
    If Me.IsHighlighted Then
        Me.UnHighlight
        Me.Highlight
    End If
    'If m_objParent.ListIndex = Me.Index Then Me.FrameBorder
End Property
'===============================================================================

'Click event on transparent Event Band (Image)
'%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
Private Sub m_objEventBand_Click()
    If Not m_objParent.Locked Then
        Call m_objParent.RowWasSelected(m_index, True)
    End If
End Sub
'%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%

'Moves the whole row up (initiated when a row is deleted and this row was
'   beneath the deleted row)
'===============================================================================
Public Sub MoveUpOneRow()
    Dim i As Integer
    Dim sngNewTop As Single
    Dim intNewIndex As Integer
    '
    sngNewTop = m_top - m_height
    intNewIndex = m_index - 1
    For i = 1 To m_collRowElements.Count
        With m_collRowElements.Item(i)
            .Name = Replace(.Name, m_index & STR_RC_SEPARATOR _
                , intNewIndex & STR_RC_SEPARATOR)
            .Top = .Top - m_height
        End With
    Next i
    With m_objEventBand
        .Name = Replace(.Name, m_index, intNewIndex)
        .Top = sngNewTop
    End With
    With m_objRowBand
        .Name = Replace(.Name, m_index, intNewIndex)
        .Top = sngNewTop
    End With
    m_top = sngNewTop
    m_index = intNewIndex
End Sub
'===============================================================================

'ResizeRowAndChangeFont called from Parent when Font has changed for whole class
'-------------------------------------------------------------------------------
Public Sub ResizeRowAndChangeFont()
    Dim i As Integer
    '
    m_height = m_objParent.RowHeight
    m_top = (m_index - 1) * m_height
    m_objRowBand.Height = m_height
    m_objRowBand.Top = m_top
    m_objEventBand.Height = m_height
    m_objEventBand.Top = m_top
    '
    If m_collRowElements.Count > 0 Then
        For i = 1 To m_collRowElements.Count
            If m_collRowElements.Item(i).Tag <> STR_COLOR_BLOCK Then
                With m_collRowElements.Item(i)
                    .Height = m_height
                    .Top = m_top
                    .Font.Weight = m_objParent.Font.Weight
                    .Font.Charset = m_objParent.Font.Charset
                    .Font.Name = m_objParent.Font.Name
                    .Font.size = m_objParent.Font.size
                    'Font boolean values must be last (for example .Weight influences .Bold)
                    .Font.Bold = m_objParent.Font.Bold
                    .Font.Italic = m_objParent.Font.Italic
                    .Font.Strikethrough = m_objParent.Font.Striketrough
                    .Font.Underline = m_objParent.Font.Underline
                End With
            Else
                With m_collRowElements.Item(i)
                    .Height = m_height - EN_COLOR_BLOCK.OFFSET_TOP - _
                        EN_COLOR_BLOCK.OFFSET_BOTTOM
                    .Top = m_top + EN_COLOR_BLOCK.OFFSET_TOP
                End With
            End If
        Next i
    End If
End Sub
'-------------------------------------------------------------------------------

'Get the RowBand object
'===============================================================================
Public Property Get RowBand() As MSForms.Label
    Set RowBand = m_objRowBand
End Property
'===============================================================================

'Set New Column Widths
'-------------------------------------------------------------------------------
Public Sub SetNewColumnWidths()
    Dim i As Integer
    Dim j As Integer
    Dim tempLeft As Single
    Dim tempWidth As Single
    
    If m_collRowElements.Count > 0 Then
        For i = 1 To m_collRowElements.Count
            tempLeft = 0
            For j = 1 To i - 1
                tempLeft = tempLeft + m_objParent.ColumnWidth(j)
            Next j
            If m_collRowElements.Item(i).Tag <> STR_COLOR_BLOCK Then
                m_collRowElements.Item(i).Left = tempLeft
                m_collRowElements.Item(i).Width = m_objParent.ColumnWidth(i)
            Else
                Select Case m_textAlign
                    Case fmTextAlignCenter
                        m_collRowElements.Item(i).Left = tempLeft + (EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL + _
                            EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG) / 2
                    Case fmTextAlignLeft
                        m_collRowElements.Item(i).Left = tempLeft + EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL
                    Case fmTextAlignRight
                        m_collRowElements.Item(i).Left = tempLeft + EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG
                End Select
                tempWidth = m_objParent.ColumnWidth(i) - EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG - _
                    EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL
                If tempWidth >= EN_COLOR_BLOCK.MINIMUM_WIDTH Then
                    m_collRowElements.Item(i).Width = tempWidth
                Else
                    If m_collRowElements.Item(i).Left - tempLeft > EN_COLOR_BLOCK.MINIMUM_WIDTH Then
                        m_collRowElements.Item(i).Left = m_collRowElements.Item(i).Left - _
                            EN_COLOR_BLOCK.MINIMUM_WIDTH + tempWidth
                    End If
                    m_collRowElements.Item(i).Width = EN_COLOR_BLOCK.MINIMUM_WIDTH
                End If
            End If
        Next i
    End If
End Sub
'-------------------------------------------------------------------------------

'Switch with Row routine
'-------------------------------------------------------------------------------
Public Sub SwapWithRow(objRow As clsListBoxRow)
    Dim intTempIndex As Integer
    Dim intNewIndex As Integer
    Dim intCurrIndex As Integer
    Dim sngCurrTop As Single
    Dim sngNewTop As Single
    Dim i As Integer
    '
    sngCurrTop = m_top
    intCurrIndex = m_index
    intNewIndex = objRow.index
    '
    'New position but intermediary name and index
    '---------------------------------------------------------------------------
    intTempIndex = m_objParent.ListCount + 1
    sngNewTop = objRow.Top
    '
    For i = 1 To m_collRowElements.Count
        With m_collRowElements.Item(i)
            .Name = Replace(.Name, m_index & STR_RC_SEPARATOR _
                , intTempIndex & STR_RC_SEPARATOR)
            Select Case .Tag
                Case STR_COLOR_BLOCK
                    .Top = sngNewTop + EN_COLOR_BLOCK.OFFSET_TOP
                Case STR_TEXT_BLOCK
                    .Top = sngNewTop
                Case Else
                    .Top = sngNewTop
            End Select
        End With
    Next i
    With m_objEventBand
        .Name = Replace(.Name, m_index, intTempIndex)
        .Top = sngNewTop
    End With
    With m_objRowBand
        .Name = Replace(.Name, m_index, intTempIndex)
        .Top = sngNewTop
    End With
    m_top = sngNewTop
    m_index = intTempIndex
    '---------------------------------------------------------------------------
    '
    'Position the other row (the one received as parameter)
    '---------------------------------------------------------------------------
    For i = 1 To objRow.elemCount
        With objRow.ElementCollection.Item(i)
            .Name = Replace(.Name, objRow.index & STR_RC_SEPARATOR _
                , intCurrIndex & STR_RC_SEPARATOR)
            Select Case .Tag
                Case STR_COLOR_BLOCK
                    .Top = sngCurrTop + EN_COLOR_BLOCK.OFFSET_TOP
                Case STR_TEXT_BLOCK
                    .Top = sngCurrTop
                Case Else
                    .Top = sngCurrTop
            End Select
        End With
    Next i
    With objRow.EventBand
        .Name = Replace(.Name, m_index, intTempIndex)
        .Top = sngCurrTop
    End With
    With objRow.RowBand
        .Name = Replace(.Name, m_index, intTempIndex)
        .Top = sngCurrTop
    End With
    objRow.Top = sngCurrTop
    objRow.index = intCurrIndex
    '---------------------------------------------------------------------------
    '
    'This row correct name and index
    '---------------------------------------------------------------------------
    For i = 1 To m_collRowElements.Count
        With m_collRowElements.Item(i)
            .Name = Replace(.Name, m_index & STR_RC_SEPARATOR _
                , intNewIndex & STR_RC_SEPARATOR)
        End With
    Next i
    With m_objEventBand
        .Name = Replace(.Name, m_index, intNewIndex)
    End With
    With m_objRowBand
        .Name = Replace(.Name, m_index, intNewIndex)
    End With
    m_index = intNewIndex
    '---------------------------------------------------------------------------
End Sub
'-------------------------------------------------------------------------------

'TextAlign property. Also aligns the ColorBlocks!
'===============================================================================
Public Property Get TextAlign() As fmTextAlign
    TextAlign = m_textAlign
End Property
Public Property Let TextAlign(ByVal txtAlign As fmTextAlign)
    Dim i As Integer
    Dim j As Integer
    Dim tempLeft As Single
    Dim tempWidth As Single
    '
    m_textAlign = txtAlign
    If m_collRowElements.Count > 0 Then
        For i = 1 To m_collRowElements.Count
            Select Case m_collRowElements.Item(i).Tag
                Case STR_TEXT_BLOCK
                    m_collRowElements.Item(i).TextAlign = m_textAlign
                Case STR_COLOR_BLOCK
                    tempLeft = 0
                    For j = 1 To i - 1
                        tempLeft = tempLeft + m_objParent.ColumnWidth(j)
                    Next j
                    Select Case m_textAlign
                        Case fmTextAlignCenter
                            m_collRowElements.Item(i).Left = tempLeft + (EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL + _
                                EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG) / 2
                        Case fmTextAlignLeft
                            m_collRowElements.Item(i).Left = tempLeft + EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL
                        Case fmTextAlignRight
                            m_collRowElements.Item(i).Left = tempLeft + EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG
                    End Select
                    tempWidth = m_objParent.ColumnWidth(i) - EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_BIG - _
                        EN_COLOR_BLOCK.OFFSET_LEFT_RIGHT_SMALL
                    If tempWidth < EN_COLOR_BLOCK.MINIMUM_WIDTH Then
                        If m_collRowElements.Item(i).Left - tempLeft > EN_COLOR_BLOCK.MINIMUM_WIDTH Then
                            m_collRowElements.Item(i).Left = m_collRowElements.Item(i).Left - _
                                EN_COLOR_BLOCK.MINIMUM_WIDTH + tempWidth
                        End If
                        m_collRowElements.Item(i).Width = EN_COLOR_BLOCK.MINIMUM_WIDTH
                    End If
                Case Else
                    'Do nothing
            End Select
        Next i
    End If
End Property
'===============================================================================

'Top property
'===============================================================================
Public Property Get Top() As Single
    Top = m_top
End Property
Public Property Let Top(ByVal sngTop As Single)
    m_top = sngTop
End Property
'===============================================================================

'UnFrameBorder. Remove the row border
'-------------------------------------------------------------------------------
Public Sub UnFrameBorder()
    Dim i As Integer
    Dim objLabel As MSForms.Label
    '
    m_objRowBand.borderColor = m_borderColor
    m_objRowBand.BorderStyle = fmBorderStyleNone
    If Not m_highlighted Then
        For i = 1 To m_collRowElements.Count
            Set objLabel = m_collRowElements(i)
            With objLabel
                Select Case .Tag
                    Case STR_COLOR_BLOCK
                        'Do nothing
                    Case STR_TEXT_BLOCK
                        .BackStyle = fmBackStyleOpaque
                    Case Else
                        'Do nothing
                End Select
            End With
        Next i
    End If
End Sub
'-------------------------------------------------------------------------------

'UnHighlight the row
'-------------------------------------------------------------------------------
Public Sub UnHighlight()
    Dim i As Integer
    Dim objLabel As MSForms.Label
    '
    If m_highlighted Then
        m_highlighted = False
        m_objRowBand.BackColor = m_backColor
        '
        For i = 1 To m_collRowElements.Count
            Set objLabel = m_collRowElements(i)
            With objLabel
                Select Case .Tag
                    Case STR_COLOR_BLOCK
                        'Do nothing
                    Case STR_TEXT_BLOCK
                        .BackStyle = fmBackStyleOpaque
                        .ForeColor = m_foreColor
                    Case Else
                        'Do nothing
                End Select
            End With
        Next i
    End If
End Sub
'-------------------------------------------------------------------------------
