VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Image"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's Image (vb6-lang/21-controls-a.md "Image"): a picture without a window.
Option Explicit
Inherits Windowless
Hides BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru TabIndex RightToLeft
Shows DataSource DataField DataMember DataChanged DataFormat

Private mPicture As StdPicture
Private mStretch As Boolean
Private mBorder As Long

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    Set mPicture = NoPicture()
    mStretch = False: mBorder = 0
End Sub

Friend Property Get BoundValue() As Variant
    BoundValue = FieldOfPicture(mPicture)
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Set Picture = PictureOfField(NewValue)
End Property

Friend Property Get TakesTab() As Boolean
End Property

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As Image
    CopyControl Other
    Set o = Other
    Set mPicture = o.Picture
    mStretch = o.Stretch: mBorder = o.BorderStyle
End Sub

Friend Sub Build()
    Fit
End Sub

Friend Property Get OleKind() As Long
    OleKind = 4
End Property

Friend Property Get OlePicture() As StdPicture
    Set OlePicture = Picture
End Property

Friend Property Set OlePicture(ByVal NewPicture As StdPicture)
    Set Picture = NewPicture
End Property

' Without Stretch it is as large as its picture.
Private Sub Fit()
    Dim e As Long
    If mStretch Or mPicture.IsEmpty Then Exit Sub
    e = 2 * EdgeOf(mBorder)
    PutSize ToTwips(ToPixels(TwipsLeft)), ToTwips(ToPixels(TwipsTop)), ToTwips(mPicture.PixW + e), ToTwips(mPicture.PixH + e)
End Sub

Friend Function IsSolid() As Boolean
    IsSolid = mPicture.FillsAll And mStretch
End Function

Friend Sub Draw(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, w As Long, h As Long
    PixelPlace r
    DrawBorder Dc, r, mBorder
    If mPicture.IsEmpty Then Exit Sub
    w = r(2) - r(0): h = r(3) - r(1)
    If w <= 0 Or h <= 0 Then Exit Sub
    If mStretch Then
        mPicture.Draw Dc, r(0), r(1), w, h, 0, 0, mPicture.PixW, mPicture.PixH, vbSrcCopy
    Else
        Win32.SaveDC Dc
        Win32.IntersectClipRect Dc, r(0), r(1), r(2), r(3)
        mPicture.Draw Dc, r(0), r(1), mPicture.PixW, mPicture.PixH, 0, 0, mPicture.PixW, mPicture.PixH, vbSrcCopy
        Win32.RestoreDC Dc, -1
    End If
End Sub

Public Property Get Picture() As StdPicture
Attribute Picture.VB_UserMemId = 0
    Ready
    Set Picture = mPicture
End Property

Public Property Set Picture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mPicture = NoPicture() Else Set mPicture = NewPicture.Still()
    If Not IsRaw Then Fit: Altered
    Redraw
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
    If Not IsRaw Then Fit
    Redraw
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mBorder = NewStyle
    If Not IsRaw Then Fit
    Redraw
End Property
