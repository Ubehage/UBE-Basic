VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkImage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Image: a picture that cannot have the focus, below all that can.
Option Explicit
Inherits GtkControl
Shows DataSource DataField DataMember DataChanged DataFormat
Hides BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru RightToLeft TabIndex TabStop
Hides KeyDown KeyPress KeyUp GotFocus LostFocus Validate CausesValidation SetFocus

Private mPicture As StdPicture
Private mStretch As Boolean
Private mBorder As Long
Private mView As LongLong         ' GTK's picture
Private mPixW As Long             ' its size, in pixels
Private mPixH As Long

Friend Property Get BoundValue() As Variant
    BoundValue = FieldOfPicture(mPicture)
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Set Picture = PictureOfField(NewValue)
End Property

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    Set mPicture = NoPicture()
    mStretch = False: mBorder = 0
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkImage
    CopyControl Other
    Set o = Other
    Set mPicture = o.Picture
    mStretch = o.Stretch: mBorder = o.BorderStyle
End Sub

Friend Property Get IsLight() As Boolean
    IsLight = True
End Property

Friend Property Get TakesTab() As Boolean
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

Friend Sub Build()
    Dim w As LongLong
    w = gtk_box_new(0, 0)
    MakeArea w, ObjPtr(Me), sgPlaces
    mView = gtk_picture_new()
    gtk_widget_set_can_target mView, 0
    gtk_box_append w, mView
    If mBorder = 1 Then gtk_widget_add_css_class w, U("edged")
    PutWidget w, False
    Fit
    ShowIt
End Sub

Friend Sub Ended()
    mView = 0
End Sub

' Without Stretch it is as large as its picture.
Private Sub Fit()
    If mStretch Or mPicture.IsEmpty Then Exit Sub
    PutSize TwipsLeft, TwipsTop, ToTwips(mPicture.PixW) + TwipsOf(2 * mBorder), ToTwips(mPicture.PixH) + TwipsOf(2 * mBorder)
End Sub

Private Sub ShowIt()
    Dim t As LongLong, w As Long, h As Long, s As Double
    If mView = 0 Then Exit Sub
    s = GtkScale()
    w = mPicture.PixW: h = mPicture.PixH
    If mStretch Then
        w = (UnitsOf(CDbl(TwipsLeft) + TwipsWidth) - UnitsOf(TwipsLeft) - 2 * mBorder) * s
        h = (UnitsOf(CDbl(TwipsTop) + TwipsHeight) - UnitsOf(TwipsTop) - 2 * mBorder) * s
    End If
    t = TextureOfPicture(mPicture, w, h)
    mPixW = w: mPixH = h
    gtk_picture_set_paintable mView, t
    If t <> 0 Then g_object_unref t
    gtk_widget_queue_allocate Widget
End Sub

Friend Sub Restyle(ByVal Sized As Boolean)
    If Not Sized Or Widget = 0 Then Exit Sub
    Fit
    ShowIt
End Sub

Friend Sub PlaceChanged()
    PlaceIsNew
    If mStretch Then ShowIt
End Sub

Friend Sub PutPlaces(ByVal What As GtkSignals, ByVal Wide As Long, ByVal High As Long)
    Dim s As Double
    If What = sgCell Then PutAt Widget, 0, 0, Wide, High: Exit Sub
    s = GtkScale()
    If mPixW > 0 And mPixH > 0 Then PutAt mView, 0, 0, mPixW / s, mPixH / s Else PutAt mView, 0, 0, 1, 1
End Sub

Public Property Get Picture() As StdPicture
Attribute Picture.VB_UserMemId = 0
    Ready
    Set Picture = mPicture
End Property

Public Property Set Picture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mPicture = NoPicture() Else Set mPicture = NewPicture.Still()
    If IsRaw Then Exit Property
    Fit
    ShowIt
End Property

Public Property Let Picture(ByVal NewPicture As StdPicture)
    Set Picture = NewPicture
End Property

Public Property Get Stretch() As Boolean
    Ready
    Stretch = mStretch
End Property

Public Property Let Stretch(ByVal NewStretch As Boolean)
    Ready
    mStretch = NewStretch
    If IsRaw Then Exit Property
    Fit
    ShowIt
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mBorder = NewStyle
    If Widget = 0 Then Exit Property
    If mBorder = 1 Then gtk_widget_add_css_class Widget, U("edged") Else gtk_widget_remove_css_class Widget, U("edged")
    Fit
    ShowIt
End Property
