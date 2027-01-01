VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkShape"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Shape: a rectangle, a square, an oval, a circle, or one of the first two with round corners.
Option Explicit
Inherits GtkDrawn

Private mShape As Long
Private mSolid As Long            ' BackStyle
Private mFill As Long             ' FillStyle
Private mFillColor As Long

Friend Sub Reset()
    ResetShared vbButtonText, vbWindowBackground
    mShape = 0: mSolid = 0: mFill = 1: mFillColor = 0
    ResetInk
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkShape
    CopyControl Other
    Set o = Other
    mShape = o.Shape: mSolid = o.BackStyle: mFill = o.FillStyle: mFillColor = o.FillColor
    Ink.Take o.Ink
End Sub

Private Sub PixelPlace(ByRef R() As Long)
    R(0) = ToPixels(TwipsLeft): R(1) = ToPixels(TwipsTop)
    R(2) = ToPixels(CDbl(TwipsLeft) + TwipsWidth): R(3) = ToPixels(CDbl(TwipsTop) + TwipsHeight)
End Sub

' A wide border goes beyond its place.
Friend Sub Touches(ByRef R() As Long)
    Dim e As Long
    PixelPlace R
    e = Ink.Width \ 2 + 1
    R(0) = R(0) - e: R(1) = R(1) - e: R(2) = R(2) + e: R(3) = R(3) + e
End Sub

Friend Sub DrawOn(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim r(0 To 3) As Long, was As Long, pen As LongLong, brush As LongLong, w As Long, h As Long, d As Long, back As Long
    PixelPlace r
    r(0) = r(0) - X: r(1) = r(1) - Y: r(2) = r(2) - X: r(3) = r(3) - Y
    w = r(2) - r(0): h = r(3) - r(1)
    If (mShape And 1) = 1 Then
        ' a square, a circle: in the middle
        If w > h Then r(0) = r(0) + (w - h) \ 2: w = h
        If h > w Then r(1) = r(1) + (h - w) \ 2: h = w
        r(2) = r(0) + w: r(3) = r(1) + h
    End If
    back = RealColor(BackColor)
    was = Win32.SaveDC(Dc)
    If mSolid = 1 Then
        Win32.SetBkMode Dc, 2                                        ' OPAQUE
        Win32.SetBkColor Dc, back
    Else
        Win32.SetBkMode Dc, 1
    End If
    pen = PenNow()
    Win32.SelectObject Dc, pen
    Select Case mFill
    Case 0: brush = Win32.CreateSolidBrush(RealColor(mFillColor))
    Case 1: If mSolid = 1 Then brush = Win32.CreateSolidBrush(back)
    Case Else: brush = Win32.CreateHatchBrush(mFill - 2, RealColor(mFillColor))
    End Select
    If brush = 0 Then Win32.SelectObject Dc, Win32.GetStockObject(5) Else Win32.SelectObject Dc, brush        ' HOLLOW_BRUSH
    Select Case mShape
    Case 0, 1: Win32.Rectangle Dc, r(0), r(1), r(2), r(3)
    Case 2, 3: Win32.Ellipse Dc, r(0), r(1), r(2), r(3)
    Case Else
        d = IIf(w < h, w, h) \ 4
        Win32.RoundRect Dc, r(0), r(1), r(2), r(3), d, d
    End Select
    Win32.RestoreDC Dc, was
    Win32.DeleteObject pen
    If brush <> 0 Then Win32.DeleteObject brush
End Sub

Friend Sub LooksChanged()
    AskDraw                                                         ' (BackColor is for its inside only)
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Shape() As Integer
Attribute Shape.VB_UserMemId = 0
    Ready
    Shape = mShape
End Property

Public Property Let Shape(ByVal NewShape As Integer)
    Ready
    If NewShape < 0 Or NewShape > 5 Then RaiseNumber 380
    mShape = NewShape
    AskDraw
End Property

Public Property Get BackStyle() As Integer
    Ready
    BackStyle = mSolid
End Property

Public Property Let BackStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mSolid = NewStyle
    AskDraw
End Property

Public Property Get FillStyle() As Integer
    Ready
    FillStyle = mFill
End Property

Public Property Let FillStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 7 Then RaiseNumber 380
    mFill = NewStyle
    AskDraw
End Property

Public Property Get FillColor() As Long
    Ready
    FillColor = mFillColor
End Property

Public Property Let FillColor(ByVal NewColor As Long)
    Ready
    CheckColor NewColor
    mFillColor = NewColor
    AskDraw
End Property
