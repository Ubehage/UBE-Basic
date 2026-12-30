VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkLine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Line: from X1, Y1 to X2, Y2.
Option Explicit
Inherits GtkDrawn
Hides BackColor Left Top Width Height Move

Private mEnds(0 To 3) As Long     ' X1, Y1, X2, Y2 in twips

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    Erase mEnds
    ResetInk
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkLine, i As Long
    CopyControl Other
    Set o = Other
    For i = 0 To 3
        mEnds(i) = o.EndAt(i)
    Next
    Ink.Take o.Ink
End Sub

Friend Property Get EndAt(ByVal Which As Long) As Long
    EndAt = mEnds(Which)
End Property

Friend Sub Touches(ByRef R() As Long)
    Dim i As Long, t As Long, e As Long
    For i = 0 To 3
        R(i) = ToPixels(mEnds(i))
    Next
    For i = 0 To 1
        If R(i) > R(i + 2) Then t = R(i): R(i) = R(i + 2): R(i + 2) = t
    Next
    e = Ink.Width \ 2 + 2
    R(0) = R(0) - e: R(1) = R(1) - e: R(2) = R(2) + e: R(3) = R(3) + e
End Sub

Friend Sub DrawOn(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim was As Long, pen As LongLong
    was = Win32.SaveDC(Dc)
    pen = PenNow()
    Win32.SelectObject Dc, pen
    Win32.SetBkMode Dc, 1                                            ' TRANSPARENT
    Win32.MoveToEx Dc, ToPixels(mEnds(0)) - X, ToPixels(mEnds(1)) - Y, 0
    Win32.LineTo Dc, ToPixels(mEnds(2)) - X, ToPixels(mEnds(3)) - Y
    Win32.RestoreDC Dc, was
    Win32.DeleteObject pen
End Sub

Private Function Units() As Scales
    Set Units = GtkAt(BoxAddress).Units
End Function

Private Sub PutEnd(ByVal Which As Long, ByVal NewPlace As Single)
    Ready
    If IsRaw Then
        mEnds(Which) = NewPlace
    ElseIf (Which And 1) = 0 Then
        mEnds(Which) = Units().TwipsX(NewPlace)
    Else
        mEnds(Which) = Units().TwipsY(NewPlace)
    End If
    AskDraw
End Sub

' ---------------------------------------------------------------- the members

Public Property Get [_Default]() As Boolean
Attribute [_Default].VB_UserMemId = 0
    [_Default] = Visible
End Property

Public Property Let [_Default](ByVal NewValue As Boolean)
    Visible = NewValue
End Property

Public Property Get X1() As Single
    Ready
    X1 = Units().PlaceX(mEnds(0))
End Property

Public Property Let X1(ByVal NewX As Single)
    PutEnd 0, NewX
End Property

Public Property Get Y1() As Single
    Ready
    Y1 = Units().PlaceY(mEnds(1))
End Property

Public Property Let Y1(ByVal NewY As Single)
    PutEnd 1, NewY
End Property

Public Property Get X2() As Single
    Ready
    X2 = Units().PlaceX(mEnds(2))
End Property

Public Property Let X2(ByVal NewX As Single)
    PutEnd 2, NewX
End Property

Public Property Get Y2() As Single
    Ready
    Y2 = Units().PlaceY(mEnds(3))
End Property

Public Property Let Y2(ByVal NewY As Single)
    PutEnd 3, NewY
End Property
