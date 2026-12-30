VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Line"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's Line (vb6-lang/22-controls-b.md "Shape and Line"): from X1, Y1 to X2, Y2.
Option Explicit
Inherits Windowless
Hides BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru TabIndex RightToLeft Appearance Enabled MousePointer MouseIcon
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides DragMode DragIcon Drag DragOver DragDrop
Hides WhatsThisHelpID Left Top Width Height Move Click DblClick MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel TouchDown TouchMove TouchUp TouchCancel Zoom Rotate CompositionBegin CompositionChange CompositionEnd ContextMenu ShowWhatsThis

Private mAt(0 To 3) As Long       ' X1, Y1, X2, Y2 in twips
Private mInk As StrokeData

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    Erase mAt
    Set mInk = New StrokeData
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As Line, i As Long
    CopyControl Other
    Set o = Other
    For i = 0 To 3
        mAt(i) = o.EndAt(i)
    Next
    mInk.Take o.Ink
End Sub

Friend Property Get EndAt(ByVal Which As Long) As Long
    EndAt = mAt(Which)
End Property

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

Friend Sub Redraw()
    Dim r(0 To 3) As Long, v As Visual, e As Long, i As Long, t As Long
    Set v = BoxOf()
    If v Is Nothing Then Exit Sub
    For i = 0 To 3
        r(i) = ToPixels(mAt(i))
    Next
    For i = 0 To 1
        If r(i) > r(i + 2) Then t = r(i): r(i) = r(i + 2): r(i + 2) = t
    Next
    e = mInk.Width \ 2 + 2
    r(0) = r(0) - e: r(1) = r(1) - e: r(2) = r(2) + e: r(3) = r(3) + e
    v.Spoil VarPtr(r(0)), True
End Sub

Friend Sub Draw(ByVal Dc As LongLong)
    Dim was As Long, pen As LongLong
    was = Win32.SaveDC(Dc)
    pen = mInk.Pen()
    Win32.SelectObject Dc, pen
    Win32.SetBkMode Dc, 1                                            ' TRANSPARENT
    Win32.SetROP2 Dc, mInk.Mode
    Win32.MoveToEx Dc, ToPixels(mAt(0)), ToPixels(mAt(1)), 0
    Win32.LineTo Dc, ToPixels(mAt(2)), ToPixels(mAt(3))
    Win32.RestoreDC Dc, was
    Win32.DeleteObject pen
End Sub

Private Sub PutEnd(ByVal Which As Long, ByVal Place As Single)
    Ready
    Redraw
    If IsRaw Then
        mAt(Which) = Place
    ElseIf (Which And 1) = 0 Then
        mAt(Which) = Around.TwipsX(Place)
    Else
        mAt(Which) = Around.TwipsY(Place)
    End If
    Redraw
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
    X1 = Around.PlaceX(mAt(0))
End Property

Public Property Let X1(ByVal NewX As Single)
    PutEnd 0, NewX
End Property

Public Property Get Y1() As Single
    Ready
    Y1 = Around.PlaceY(mAt(1))
End Property

Public Property Let Y1(ByVal NewY As Single)
    PutEnd 1, NewY
End Property

Public Property Get X2() As Single
    Ready
    X2 = Around.PlaceX(mAt(2))
End Property

Public Property Let X2(ByVal NewX As Single)
    PutEnd 2, NewX
End Property

Public Property Get Y2() As Single
    Ready
    Y2 = Around.PlaceY(mAt(3))
End Property

Public Property Let Y2(ByVal NewY As Single)
    PutEnd 3, NewY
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
