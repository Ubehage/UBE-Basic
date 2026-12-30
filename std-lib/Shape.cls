VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Shape"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's Shape (vb6-lang/22-controls-b.md "Shape and Line"): the mouse goes through it.
Option Explicit
Inherits Windowless
Hides ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru TabIndex RightToLeft Appearance Enabled MousePointer MouseIcon
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides DragMode DragIcon Drag DragOver DragDrop
Hides WhatsThisHelpID Click DblClick MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel TouchDown TouchMove TouchUp TouchCancel Zoom Rotate CompositionBegin CompositionChange CompositionEnd ContextMenu ShowWhatsThis

Private mShape As Long
Private mSolid As Long            ' BackStyle
Private mFill As Long             ' FillStyle
Private mFillColor As Long
Private mInk As StrokeData        ' BorderColor, BorderStyle, BorderWidth, DrawMode

Friend Sub Reset()
    ResetShared vbButtonText, vbWindowBackground
    mShape = 0: mSolid = 0: mFill = 1: mFillColor = 0
    Set mInk = New StrokeData
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As Shape
    CopyControl Other
    Set o = Other
    mShape = o.Shape: mSolid = o.BackStyle: mFill = o.FillStyle: mFillColor = o.FillColor
    mInk.Take o.Ink
End Sub

Friend Property Get Ink() As StrokeData
    Set Ink = mInk
End Property

' (VB6's does nothing.)
Public Sub Drag(Optional ByVal Action As Integer = 1)
End Sub

Friend Property Get TakesTab() As Boolean
End Property

Friend Function Holds(ByVal X As Long, ByVal Y As Long) As Boolean
End Function

' A wide border goes beyond its place.
Friend Sub Redraw()
    Dim r(0 To 3) As Long, v As Visual, e As Long
    Set v = BoxOf()
    If v Is Nothing Then Exit Sub
    PixelPlace r
    e = mInk.Width \ 2 + 1
    r(0) = r(0) - e: r(1) = r(1) - e: r(2) = r(2) + e: r(3) = r(3) + e
    v.Spoil VarPtr(r(0)), True
End Sub

Friend Sub Draw(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, was As Long, pen As LongLong, brush As LongLong, w As Long, h As Long, d As Long
    PixelPlace r
    w = r(2) - r(0): h = r(3) - r(1)
    If (mShape And 1) = 1 Then
        ' a square, a circle: in the middle
        If w > h Then r(0) = r(0) + (w - h) \ 2: w = h
        If h > w Then r(1) = r(1) + (h - w) \ 2: h = w
        r(2) = r(0) + w: r(3) = r(1) + h
    End If
    was = Win32.SaveDC(Dc)
    If mSolid = 1 Then
        Win32.SetBkMode Dc, 2                                        ' OPAQUE
        Win32.SetBkColor Dc, RealColor(OwnBack)
    Else
        Win32.SetBkMode Dc, 1
    End If
    pen = mInk.Pen()
    Win32.SelectObject Dc, pen
    Select Case mFill
    Case 0: brush = Win32.CreateSolidBrush(RealColor(mFillColor))
    Case 1: If mSolid = 1 Then brush = Win32.CreateSolidBrush(RealColor(OwnBack))
    Case Else: brush = Win32.CreateHatchBrush(mFill - 2, RealColor(mFillColor))
    End Select
    If brush = 0 Then Win32.SelectObject Dc, Win32.GetStockObject(5) Else Win32.SelectObject Dc, brush        ' HOLLOW_BRUSH
    Win32.SetROP2 Dc, mInk.Mode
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
    Redraw
End Property

Public Property Get BackStyle() As Integer
    Ready
    BackStyle = mSolid
End Property

Public Property Let BackStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mSolid = NewStyle
    Redraw
End Property

Public Property Get FillStyle() As Integer
    Ready
    FillStyle = mFill
End Property

Public Property Let FillStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 7 Then RaiseNumber 380
    mFill = NewStyle
    Redraw
End Property

Public Property Get FillColor() As Long
    Ready
    FillColor = mFillColor
End Property

Public Property Let FillColor(ByVal NewColor As Long)
    Ready
    CheckColor NewColor
    mFillColor = NewColor
    Redraw
End Property

Public Property Get BorderColor() As Long
    Ready
    BorderColor = mInk.Color
End Property

Public Property Let BorderColor(ByVal NewColor As Long)
    Ready
    mInk.Color = NewColor
    Redraw
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mInk.Style
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    mInk.Style = NewStyle
    Redraw
End Property

Public Property Get BorderWidth() As Integer
    Ready
    BorderWidth = mInk.Width
End Property

Public Property Let BorderWidth(ByVal NewWidth As Integer)
    Ready
    If NewWidth < mInk.Width Then Redraw
    mInk.Width = NewWidth
    Redraw
End Property

Public Property Get DrawMode() As Integer
    Ready
    DrawMode = mInk.Mode
End Property

Public Property Let DrawMode(ByVal NewMode As Integer)
    Ready
    mInk.Mode = NewMode
    Redraw
End Property
