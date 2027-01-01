VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Windowless"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A control without a window (Label, Image): what it stands on draws it and gives it the mouse (Board.cls).
Option Explicit
Inherits Control
Hides TabStop CausesValidation SetFocus hWnd HelpContextID GotFocus LostFocus KeyDown KeyPress KeyUp Validate WindowMessage

Friend Function CanFocus() As Boolean
End Function

Friend Property Get ListRank() As Long
    ListRank = 1
End Property

' Its place in what it stands on, in pixels.
Friend Sub PixelPlace(R() As Long)
    R(0) = ToPixels(TwipsLeft): R(1) = ToPixels(TwipsTop)
    R(2) = R(0) + ToPixels(TwipsWidth): R(3) = R(1) + ToPixels(TwipsHeight)
End Sub

Friend Function Holds(ByVal X As Long, ByVal Y As Long) As Boolean
    Dim r(0 To 3) As Long
    PixelPlace r
    Holds = X >= r(0) And X < r(2) And Y >= r(1) And Y < r(3)
End Function

' Nothing of what is behind shows through it.
Friend Function IsSolid() As Boolean
End Function

' R (left, top, right, bottom) lies on it, and nothing shows through there.
Friend Function Covers(R() As Long) As Boolean
    Dim p(0 To 3) As Long
    If Not OwnShown Then Exit Function
    If Not IsSolid() Then Exit Function
    PixelPlace p
    Covers = R(0) >= p(0) And R(1) >= p(1) And R(2) <= p(2) And R(3) <= p(3)
End Function

' What it covers has to be drawn again.
Friend Sub Redraw()
    Dim r(0 To 3) As Long, v As Visual
    Set v = BoxOf()
    If v Is Nothing Then Exit Sub
    PixelPlace r
    v.Spoil VarPtr(r(0)), True
End Sub

Friend Sub LooksChanged()
    Redraw
End Sub

Friend Sub SideTurned()
    If Not IsRaw Then LooksChanged
End Sub

' It is drawn again at once.
Public Sub Refresh()
    Dim v As Visual
    Ready
    Redraw
    Set v = BoxOf()
    If Not v Is Nothing Then v.UpdateNow
End Sub

Friend Sub EnabledChanged()
    Redraw
End Sub

Friend Sub ShownChanged()
    Redraw
End Sub

Friend Sub PlaceChanged()
    Dim v As Visual
    Set v = BoxOf()
    If Not v Is Nothing Then v.Spoil 0, True
End Sub

Friend Sub ToFront(ByVal Front As Boolean)
    FormOf().OrderLabel Me, Front
    Redraw
End Sub

' The edge around it: Border is its BorderStyle. What it takes of a side, in pixels.
Friend Function EdgeOf(ByVal Border As Long) As Long
    If Border = 1 Then EdgeOf = 1 + OwnAppearance
End Function

' Draws the edge in R and makes R what is left.
Friend Sub DrawBorder(ByVal Dc As LongLong, R() As Long, ByVal Border As Long)
    Dim brush As LongLong, e As Long
    e = EdgeOf(Border)
    If e = 0 Then Exit Sub
    If e = 2 And StylesOn(FormOf().Handle) Then
        StyledLines Dc, R, RealColor(OwnBack), False
    ElseIf e = 2 Then
        Win32.DrawEdge Dc, VarPtr(R(0)), 10, 15                      ' EDGE_SUNKEN, BF_RECT
    Else
        brush = Win32.CreateSolidBrush(Win32.GetSysColor(6))         ' COLOR_WINDOWFRAME
        Win32.FrameRect Dc, VarPtr(R(0)), brush
        Win32.DeleteObject brush
    End If
    R(0) = R(0) + e: R(1) = R(1) + e: R(2) = R(2) - e: R(3) = R(3) - e
End Sub
