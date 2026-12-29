VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StrokeData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The line that a Shape or a Line is drawn with.
Option Explicit

Private mColor As Long
Private mStyle As Long
Private mWidth As Long
Private mMode As Long

Private Sub Class_Initialize()
    mColor = vbWindowText: mStyle = 1: mWidth = 1: mMode = 13
End Sub

Friend Sub Take(ByVal Other As StrokeData)
    mColor = Other.Color: mStyle = Other.Style: mWidth = Other.Width: mMode = Other.Mode
End Sub

' A pen of Windows, for the caller to delete.
Friend Function Pen() As LongLong
    Pen = Win32.CreatePen(Choose(mStyle + 1, 5, 0, 1, 2, 3, 4, 6), mWidth, RealColor(mColor))      ' PS_NULL, PS_SOLID, PS_DASH ... PS_INSIDEFRAME
End Function

Friend Property Get Color() As Long
    Color = mColor
End Property

Friend Property Let Color(ByVal NewColor As Long)
    CheckColor NewColor
    mColor = NewColor
End Property

Friend Property Get Style() As Long
    Style = mStyle
End Property

Friend Property Let Style(ByVal NewStyle As Long)
    If NewStyle < 0 Or NewStyle > 6 Then RaiseNumber 380
    mStyle = NewStyle
End Property

Friend Property Get Width() As Long
    Width = mWidth
End Property

Friend Property Let Width(ByVal NewWidth As Long)
    If NewWidth < 1 Or NewWidth > 8192 Then RaiseNumber 380
    mWidth = NewWidth
End Property

Friend Property Get Mode() As Long
    Mode = mMode
End Property

Friend Property Let Mode(ByVal NewMode As Long)
    If NewMode < 1 Or NewMode > 16 Then RaiseNumber 380
    mMode = NewMode
End Property
