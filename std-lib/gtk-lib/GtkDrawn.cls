VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkDrawn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What GtkShape and GtkLine share: a drawing below all controls that can have the focus; the mouse goes through it. It is drawn with the library's own GDI, on
' both systems, and shown as a texture. GTK cannot mix it with what is below: of the values of DrawMode only 1, 11, 13 and 16 do what they do in VB6, the others
' draw as 13.
Option Explicit
Inherits GtkControl
Hides DragMode DragIcon Drag DragOver DragDrop
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru ForeColor RightToLeft Enabled MousePointer MouseIcon TabIndex TabStop HelpContextID WhatsThisHelpID ToolTipText
Hides Click DblClick MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave KeyDown KeyPress KeyUp GotFocus LostFocus Validate CausesValidation SetFocus

Private mInk As StrokeData
Private mDue As Long              ' GLib's timer: it is to be drawn anew
Private mBlock As LongLong
Private mAt(0 To 3) As Long       ' the pixels that its picture covers
Private mWide As Long             ' the area when it was drawn: what is outside of that is not drawn
Private mHigh As Long

Friend Sub ResetInk()
    Set mInk = New StrokeData
End Sub

Friend Property Get Ink() As StrokeData
    Set Ink = mInk
End Property

Friend Property Get IsLight() As Boolean
    IsLight = True
End Property

Friend Property Get TakesTab() As Boolean
End Property

Friend Sub Build()
    PutWidget gtk_picture_new(), False
    gtk_widget_set_can_target Place, 0
    AskDraw
End Sub

Friend Sub Ended()
    If mDue <> 0 Then TimeEnds mDue, mBlock
    mDue = 0
End Sub

Friend Sub AskDraw()
    If Widget <> 0 And mDue = 0 Then mDue = TimeStart(ObjPtr(Me), 0, mBlock, sgDraw)
End Sub

Friend Sub PlaceChanged()
    AskDraw
End Sub

Friend Sub Restyle(ByVal Sized As Boolean)
    AskDraw
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    If What = sgDraw Then
        mDue = 0                                                    ' (it ends with this answer)
        SysFree mBlock
        ShowIt
    Else
        Signal = ControlSignal(What, A, B, C, X, Y)
    End If
End Function

' The pixels of its container that it touches.
Friend Sub Touches(ByRef R() As Long)
End Sub

' Draws it with the container's place X, Y at 0, 0.
Friend Sub DrawOn(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long)
End Sub

Private Sub ShowIt()
    Dim t As LongLong, s As Double, i As Long, r(0 To 3) As Long
    s = GtkScale()
    GtkAt(BoxAddress).AreaPixels mWide, mHigh
    Touches r
    If r(0) < 0 Then r(0) = 0
    If r(1) < 0 Then r(1) = 0
    If r(2) > mWide Then r(2) = mWide
    If r(3) > mHigh Then r(3) = mHigh
    r(0) = Int(Int(r(0) / s) * s): r(1) = Int(Int(r(1) / s) * s)
    For i = 0 To 3: mAt(i) = r(i): Next
    If r(2) > r(0) And r(3) > r(1) And mInk.Mode <> 11 Then t = TextureOfDrawn(Me, r(0), r(1), r(2) - r(0), r(3) - r(1))
    gtk_picture_set_paintable Widget, t
    If t <> 0 Then g_object_unref t
    PlaceIsNew
End Sub

Friend Sub PutCell()
    Dim a(0 To 3) As Long, n As Long, s As Double, w As Long, h As Long
    If Place = 0 Or Not OwnShown Then Exit Sub
    GtkAt(BoxAddress).AreaPixels w, h
    If w <> mWide Or h <> mHigh Then AskDraw
    s = GtkScale()
    a(0) = mAt(0) / s: a(1) = mAt(1) / s: a(2) = (mAt(2) - mAt(0)) / s: a(3) = (mAt(3) - mAt(1)) / s
    If a(2) < 1 Then a(2) = 1
    If a(3) < 1 Then a(3) = 1
    gtk_widget_measure Place, 0, -1, VarPtr(n), 0, 0, 0
    gtk_widget_size_allocate Place, VarPtr(a(0)), -1
End Sub

' The pen for its line, for the caller to delete. The color without a setting is that of the theme's texts.
Friend Function PenNow() As LongLong
    Dim o As StrokeData
    Set o = New StrokeData
    o.Take mInk
    If o.Mode = 1 Then o.Color = 0
    If o.Mode = 16 Then o.Color = vbWhite
    If o.Color = vbWindowText Then o.Color = ThemeColor(Widget, "theme_fg_color", vbWindowText)
    PenNow = o.Pen()
End Function

' ---------------------------------------------------------------- the members

Public Property Get BorderColor() As Long
    Ready
    BorderColor = mInk.Color
End Property

Public Property Let BorderColor(ByVal NewColor As Long)
    Ready
    mInk.Color = NewColor
    AskDraw
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mInk.Style
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    mInk.Style = NewStyle
    AskDraw
End Property

Public Property Get BorderWidth() As Integer
    Ready
    BorderWidth = mInk.Width
End Property

Public Property Let BorderWidth(ByVal NewWidth As Integer)
    Ready
    mInk.Width = NewWidth
    AskDraw
End Property

Public Property Get DrawMode() As Integer
    Ready
    DrawMode = mInk.Mode
End Property

Public Property Let DrawMode(ByVal NewMode As Integer)
    Ready
    mInk.Mode = NewMode
    AskDraw
End Property
