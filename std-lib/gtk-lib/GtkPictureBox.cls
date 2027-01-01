VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkPictureBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "HasDC"
' PictureBox: an area to draw on that others can stand on too.
Option Explicit
Inherits GtkControl
Shows DataSource DataField DataMember DataChanged DataFormat
Shows ScaleMode ScaleLeft ScaleTop ScaleWidth ScaleHeight ScaleX ScaleY Scale CurrentX CurrentY DrawMode DrawStyle DrawWidth FillStyle FillColor
Shows FontTransparent AutoRedraw HasDC hDC Line Circle PSet Point Cls [@Print] TextWidth TextHeight Picture Image PaintPicture

Public Event Change()
Public Event Paint()
Public Event Resize()

Private mBorder As Long
Private mAuto As Boolean          ' AutoSize
Private mAlign As Long
Private mRank As Long             ' of those that are aligned: the later ones stand further in
Private mScales As Scales
Private mSeenW As Long            ' the area, in units
Private mSeenH As Long

Friend Property Get BoundValue() As Variant
    BoundValue = FieldOfPicture(Picture)
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Set Picture = PictureOfField(NewValue)
End Property

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mBorder = 1: mAuto = False: mAlign = 0
    Set mScales = New Scales
    ReadArea
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkPictureBox
    CopyControl Other
    Set o = Other
    mBorder = o.BorderStyle: mAuto = o.AutoSize: mAlign = o.Align: mRank = o.DockRank
    If o.HasPainter Then Painter.Surface.CopyFrom o.Painter.Surface Else mScales.Mode = o.ScaleMode
    ReadArea
End Sub

Friend Function InkPart() As String
    InkPart = "-"
End Function

Friend Property Get IsContainer() As Boolean
    IsContainer = True
End Property

Friend Property Get Area() As LongLong
    Area = Widget
End Property

Friend Property Get Units() As Scales
    Set Units = mScales
End Property

Friend Property Get OleKind() As Long
    OleKind = 4
End Property

Friend Property Get OlePicture() As StdPicture
    Set OlePicture = Picture
End Property

Friend Property Set OlePicture(ByVal NewPicture As StdPicture)
    Set Picture = NewPicture
End Property

Friend Property Get ClicksItself() As Boolean
    ClicksItself = True
End Property

Friend Property Get DockedAt() As Long
    DockedAt = mAlign
End Property

Friend Property Get DockRank() As Long
    DockRank = mRank
End Property

Friend Property Get WantsPaint() As Boolean
    If [@Handled]("GtkPictureBox", "Paint") Then WantsPaint = True
End Property

Friend Sub RaisePaint()
    RaiseEvent Paint
End Sub

Friend Sub Build()
    Dim w As LongLong
    w = gtk_box_new(0, 0)
    MakeArea w, ObjPtr(Me), sgPlaces
    gtk_widget_add_css_class w, U("ground")
    gtk_widget_set_focusable w, 1
    If mBorder = 1 Then gtk_widget_add_css_class w, U("edged")
    PutWidget w, True
    ReadArea
    If mAuto Then FitPicture
    StartPainter
End Sub

' The area inside the border.
Private Sub ReadArea()
    mSeenW = UnitsOf(CDbl(TwipsLeft) + TwipsWidth) - UnitsOf(TwipsLeft) - 2 * mBorder
    mSeenH = UnitsOf(CDbl(TwipsTop) + TwipsHeight) - UnitsOf(TwipsTop) - 2 * mBorder
    If mSeenW < 0 Then mSeenW = 0
    If mSeenH < 0 Then mSeenH = 0
    mScales.SetArea TwipsOf(mSeenW), TwipsOf(mSeenH)
End Sub

Friend Sub AreaPixels(ByRef Wide As Long, ByRef High As Long)
    Wide = mSeenW * GtkScale(): High = mSeenH * GtkScale()
End Sub

Friend Sub Restyle(ByVal Sized As Boolean)
    RestyleShared Sized
    If Not Sized Or Widget = 0 Then Exit Sub
    ReadArea
    If HasPainter Then Painter.Sized
    If mAuto Then FitPicture
End Sub

Friend Sub PlaceChanged()
    Dim w As Long, h As Long
    PlaceIsNew
    w = mSeenW: h = mSeenH
    ReadArea
    If w = mSeenW And h = mSeenH Then Exit Sub
    If HasPainter Then Painter.Sized
    If Not FormOf().IsMaking Then RaiseEvent Resize
End Sub

Friend Sub PutPlaces(ByVal What As GtkSignals, ByVal Wide As Long, ByVal High As Long)
    Dim c As GtkControl
    If What = sgCell Then PutAt Widget, 0, 0, Wide, High: Exit Sub
    If HasPainter Then Painter.PutFloor
    For Each c In FormOf().Items
        If c.BoxAddress = ObjPtr(Me) Then c.PutCell
    Next
End Sub

' AutoSize: as large as the picture.
Private Sub FitPicture()
    If mAlign <> 0 Then Exit Sub
    If Not HasPainter Then Exit Sub
    If Painter.Picture.IsEmpty Then Exit Sub
    PutSize TwipsLeft, TwipsTop, ToTwips(Painter.Picture.PixW) + TwipsOf(2 * mBorder), ToTwips(Painter.Picture.PixH) + TwipsOf(2 * mBorder)
End Sub

Friend Sub PictureIs()
    If IsRaw Then Exit Sub
    If mAuto Then FitPicture
    If FormOf().IsMaking Then Exit Sub
    Altered
    RaiseEvent Change
End Sub

' (A click gives it the focus: GTK does that only for its own widgets.)
Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    If What = sgPress Then If CanFocus() Then TakeFocus
    If Widget <> 0 Then Signal = ControlSignal(What, A, B, C, X, Y)
End Function

Public Property Get [_Default]() As StdPicture
Attribute [_Default].VB_UserMemId = 0
    Set [_Default] = Picture
End Property

Public Property Set [_Default](ByVal NewPicture As StdPicture)
    Set Picture = NewPicture
End Property

Public Property Let [_Default](ByVal NewPicture As StdPicture)
    Set Picture = NewPicture
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    If NewStyle = mBorder Then Exit Property
    mBorder = NewStyle
    If Widget = 0 Then Exit Property
    If mBorder = 1 Then gtk_widget_add_css_class Widget, U("edged") Else gtk_widget_remove_css_class Widget, U("edged")
    PlaceChanged
    If mAuto Then FitPicture
End Property

Public Property Get AutoSize() As Boolean
    Ready
    AutoSize = mAuto
End Property

Public Property Let AutoSize(ByVal NewAuto As Boolean)
    Ready
    mAuto = NewAuto
    If mAuto And Not IsRaw Then FitPicture
End Property

' The edge of the form that it keeps to: vbAlignNone, vbAlignTop, vbAlignBottom, vbAlignLeft, vbAlignRight.
Public Property Get Align() As Integer
    Ready
    Align = mAlign
End Property

Public Property Let Align(ByVal NewAlign As Integer)
    Ready
    If NewAlign < 0 Or NewAlign > 4 Then RaiseNumber 380
    If NewAlign <> mAlign And NewAlign <> 0 Then mRank = GtkFormAt(FormAddress).NextDock()
    mAlign = NewAlign
    If Not IsRaw Then FormOf().DockAll
End Property
