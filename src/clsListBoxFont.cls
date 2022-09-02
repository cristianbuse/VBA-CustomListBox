VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsListBoxFont"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'' Class: ListBoxFont
'' Description: Used with ListBox class
''Changes=======================================================================
'' Date             Programmer          Version       Change
'' -----------------------------------------------------------------------------
'' XX/01/2015       Cristian Buse       1.0.0         Written
''==============================================================================

Option Explicit

'Font members as in Microsoft ListBox Object
Private m_bold As Boolean
Private m_charset As Integer
Private m_italic As Boolean
Private m_name As String
Private m_size As Double
Private m_striketrough As Boolean
Private m_underline As Boolean
Private m_weight As Integer
Private m_enableEvents As Boolean
'
Public Event Change()

'Class Initialize Event
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
Private Sub Class_Initialize()
    m_bold = False
    m_charset = 0               '0 = default Western script
    m_italic = False
    m_name = "Tahoma"
    m_size = 8
    m_striketrough = False
    m_underline = False
    m_weight = 400
    m_enableEvents = True
End Sub
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

'Class Termination. Set member objects to nothing
' NOTE! This will not clean references to outside objects like a Parent Object
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
Private Sub Class_Terminate()
    'Nothing here
End Sub
'~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~

'Bold property
'===============================================================================
Public Property Get Bold() As Boolean
    Bold = m_bold
End Property
Public Property Let Bold(ByVal bBold As Boolean)
    If m_bold <> bBold Then
        m_bold = bBold
        If m_enableEvents Then RaiseEvent Change
    End If
End Property
'===============================================================================

'Charset property
'===============================================================================
Public Property Get Charset() As Integer
    Charset = m_charset
End Property
Public Property Let Charset(ByVal intCharset As Integer)
    If m_charset <> intCharset Then
        m_charset = intCharset
        If m_enableEvents Then RaiseEvent Change
    End If
End Property
'===============================================================================

'Italic property
'===============================================================================
Public Property Get Italic() As Boolean
    Italic = m_italic
End Property
Public Property Let Italic(ByVal bItalic As Boolean)
    If m_italic <> bItalic Then
        m_italic = bItalic
        If m_enableEvents Then RaiseEvent Change
    End If
End Property
'===============================================================================

'Name property
'===============================================================================
Public Property Get Name() As String
    Name = m_name
End Property
Public Property Let Name(ByVal tblName As String)
    If m_name <> tblName Then
        m_name = tblName
        If m_enableEvents Then RaiseEvent Change
    End If
End Property
'===============================================================================

'Size property
'===============================================================================
Public Property Get size() As Double
    size = m_size
End Property
Public Property Let size(ByVal dblSize As Double)
    If m_size <> dblSize Then
        m_size = dblSize
        If m_enableEvents Then RaiseEvent Change
    End If
End Property
'===============================================================================

'Striketrough property
'===============================================================================
Public Property Get Striketrough() As Boolean
    Striketrough = m_striketrough
End Property
Public Property Let Striketrough(ByVal bStriketrough As Boolean)
    If m_striketrough <> bStriketrough Then
        m_striketrough = bStriketrough
        If m_enableEvents Then RaiseEvent Change
    End If
End Property
'===============================================================================

'Underline property
'===============================================================================
Public Property Get Underline() As Boolean
    Underline = m_underline
End Property
Public Property Let Underline(ByVal bUnderline As Boolean)
    If m_underline <> bUnderline Then
        m_underline = bUnderline
        If m_enableEvents Then RaiseEvent Change
    End If
End Property
'===============================================================================

'Weight property
'===============================================================================
Public Property Get Weight() As Integer
    Weight = m_weight
End Property
Public Property Let Weight(ByVal intWeight As Integer)
    If m_weight <> intWeight Then
        m_weight = intWeight
        If m_enableEvents Then RaiseEvent Change
    End If
End Property
'===============================================================================

'Enable Events
'===============================================================================
Public Property Get EnableEvents() As Boolean
    EnableEvents = m_enableEvents
End Property
Public Property Let EnableEvents(ByVal bEnableEvents As Boolean)
    m_enableEvents = bEnableEvents
End Property
'===============================================================================
