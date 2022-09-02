Attribute VB_Name = "LibScreen"
Option Explicit

'Win API methods
#If Mac Then
    'No support implemented for Mac
#ElseIf VBA7 Then
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hDC As LongPtr) As Long
#Else
    Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
    Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hDC As Long) As Long
#End If

Public Enum SCREEN_AXIS
    axisX = 0
    axisY = 1
End Enum

Public Enum ROUNDING_TYPE
    roundDown_ = -2
    roundFloor = -1
    roundNormal = 0
    roundCeiling = 1
    roundUp_ = 2
End Enum

Private Const MODULE_NAME As String = "LibScreen"

'*******************************************************************************
'Convert Pixels to Points and viceversa
'*******************************************************************************
Public Function PixelsToPoints(ByVal pixels As Double _
    , Optional ByVal mAxis As SCREEN_AXIS = axisX _
) As Double
    PixelsToPoints = pixels * PixelToPointRatio(mAxis)
End Function
Public Function PointsToPixels(ByVal points As Double _
    , Optional ByVal mAxis As SCREEN_AXIS = axisX _
) As Double
    PointsToPixels = points / PixelToPointRatio(mAxis)
End Function

'===============================================================================
'Pixel to Point ratio
'===============================================================================
Private Property Get PixelToPointRatio(ByVal mAxis As SCREEN_AXIS) As Double
    Static isSet As Boolean
    Static pixelToPointRatioX As Double
    Static pixelToPointRatioY As Double
    '
    If Not isSet Then
        pixelToPointRatioX = Application.InchesToPoints(1) / GetPPI(axisX)
        pixelToPointRatioY = Application.InchesToPoints(1) / GetPPI(axisY)
        isSet = True
    End If
    '
    If mAxis = axisX Then
        PixelToPointRatio = pixelToPointRatioX
    Else
        PixelToPointRatio = pixelToPointRatioY
    End If
End Property

'*******************************************************************************
'Rounding points to exact number of pixels
'*******************************************************************************
Public Function RoundPoints(ByVal points As Double _
    , Optional ByVal roundType As ROUNDING_TYPE = roundNormal _
    , Optional ByVal mAxis As SCREEN_AXIS = axisX _
) As Double
    Dim pixels As Double: pixels = PointsToPixels(points, mAxis)
    RoundPoints = PixelsToPoints(RoundValue(pixels, roundType), mAxis)
End Function

'*******************************************************************************
'Utility. Rounds a value in the chosen rounding type
'*******************************************************************************
Private Function RoundValue(ByVal value_ As Double _
    , roundType As ROUNDING_TYPE _
) As Double
    Select Case roundType
        Case roundFloor
            RoundValue = VBA.Int(value_)
        Case roundCeiling
            RoundValue = -VBA.Int(-value_)
        Case roundDown_, roundUp_
            If roundType = roundDown_ Xor value_ > 0 Then
                RoundValue = RoundValue(value_, roundCeiling)
            Else
                RoundValue = RoundValue(value_, roundFloor)
            End If
        Case roundNormal
            RoundValue = VBA.Round(value_, 0)
        Case Else
            Err.Raise 5, MODULE_NAME & ".RoundValue", "Invalid Rounding Type"
    End Select
End Function

'*******************************************************************************
'Utility. Retrieves monitor PPI
'PPI (pixels per inch) - how many pixels the monitor has per 1 inch
'Modern monitors have equal horizontal and vertical density (pixels are squares)
'   meaning that GetPPIx and GetPPIy are equal
'In a system with multiple monitors, this value is the same for all monitors
'*******************************************************************************
Private Function GetPPI(ByVal mAxis As SCREEN_AXIS) As Long
    Const defaultPPI As Long = 96 'the most common PPI
    #If Mac Then
        GetPPI = defaultPPI
    #Else
        Const LOGPIXELSX As Long = 88
        Const LOGPIXELSY As Long = 90
        #If VBA7 Then
            Dim hDC As LongPtr
            Dim ppi As LongPtr
        #Else
            Dim hDC As Long
            Dim ppi As Long
        #End If
        '
        'Get handle to the device context of the entire screen
        hDC = GetDC(0)
        If hDC = 0 Then
            GetPPI = defaultPPI
            Exit Function
        End If
        '
        'Get device-specific information: the number of pixels per logical
        '   inch along the desired screen axis
        Dim deviceInfoIndex As Long
        '
        If mAxis = axisX Then
            deviceInfoIndex = LOGPIXELSX
        Else
            deviceInfoIndex = LOGPIXELSY
        End If
        '
        GetPPI = GetDeviceCaps(hDC, deviceInfoIndex)
        ReleaseDC 0, hDC
    #End If
End Function


