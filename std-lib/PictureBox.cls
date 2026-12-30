VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PictureBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "HasDC Negotiate"
' VB6's PictureBox (vb6-lang/21-controls-a.md "PictureBox"): an area to draw on that also holds other controls.
Option Explicit
Inherits Control
Shows ScaleMode ScaleLeft ScaleTop ScaleWidth ScaleHeight ScaleX ScaleY Scale CurrentX CurrentY DrawMode DrawStyle DrawWidth FillStyle FillColor
Shows FontTransparent AutoRedraw HasDC hDC Line Circle PSet Point Cls [@Print] TextWidth TextHeight Picture Image PaintPicture
Shows DataSource DataField DataMember DataChanged DataFormat
Shows LinkTopic LinkItem LinkMode LinkTimeout LinkExecute LinkPoke LinkRequest LinkSend

Public Event Change()
Public Event LinkOpen(Cancel As Integer)
Public Event LinkClose()
Public Event LinkError(LinkErr As Integer)
Public Event LinkNotify()
Public Event Paint()
Public Event Resize()

Private mBoard As Board
Private mBorder As Long
Private mAuto As Boolean          ' AutoSize
Private mAlign As Long
Private mRank As Long             ' of those that are aligned: the later ones stand further in
Private mClip As Boolean
Private mSeenW As Long            ' the client area at the last Resize, in pixels
Private mSeenH As Long

' Where Print would write, and its font.
Friend Function PenPlace(P() As Long) As LongLong
    Surface.PenPixels P
    PenPlace = OwnFont.Handle()
End Function

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mBorder = 1: mAuto = False: mAlign = 0: mClip = True
    If BoxAddress = FormAddress Then If FormObject(FormAddress).AlignsAll Then mAlign = 1: mRank = FormObject(FormAddress).NextDock()
    Set mBoard = New Board
    mBoard.Start ObjPtr(Me)
End Sub

Friend Sub Build()
    Dim style As Long, ex As Long
    Frame style, ex
    MakeWindow IIf(Surface.HasDC, FORM_CLASS, PLAIN_CLASS), style Or IIf(mClip, &H2000000, 0), ex, "", True     ' WS_CLIPCHILDREN
    ReadArea
    If mAuto Then Fit
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As PictureBox
    CopyControl Other
    Set o = Other
    mBorder = o.BorderStyle: mAuto = o.AutoSize: mAlign = o.Align: mRank = o.DockRank: mClip = o.ClipControls
    Surface.CopyFrom o.Surface
End Sub

' What the border is to Windows.
Private Sub Frame(ByRef Style As Long, ByRef Ex As Long)
    Style = 0: Ex = 0
    If mBorder = 0 Then Exit Sub
    If OwnAppearance = 1 Then Ex = 512 Else Style = &H800000                                     ' WS_EX_CLIENTEDGE, WS_BORDER
End Sub

Private Sub FrameChanged()
    Dim style As Long, ex As Long
    If Handle = 0 Then Exit Sub
    Frame style, ex
    Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not &H800000) Or style
    Win32.SetWindowLongPtrW Handle, -20, (Win32.GetWindowLongPtrW(Handle, -20) And Not 512) Or ex
    Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, 55                                                 ' SWP_FRAMECHANGED and nothing else
    If mAuto Then Fit
End Sub

Private Sub ReadArea()
    Dim r(0 To 3) As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    mSeenW = r(2): mSeenH = r(3)
    Units.SetArea ToTwips(r(2)), ToTwips(r(3))
End Sub

' AutoSize: as large as the picture.
Private Sub Fit()
    Dim e As Long
    If Picture.IsEmpty Or mAlign <> 0 Then Exit Sub
    If mBorder = 1 Then e = 2 + 2 * OwnAppearance
    PutSize TwipsLeft, TwipsTop, ToTwips(Picture.PixW + e), ToTwips(Picture.PixH + e)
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

' What a link sends: with AutoRedraw all that is drawn.
Friend Property Get LinkPicture() As StdPicture
    If AutoRedraw Then Set LinkPicture = Image Else Set LinkPicture = Picture
End Property

Friend Sub LinkSays(ByVal What As Long, ByVal Number As Integer, ByRef Cancel As Integer)
    Select Case What
    Case 1: RaiseEvent LinkOpen(Cancel)
    Case 2: RaiseEvent LinkClose
    Case 3: RaiseEvent LinkError(Number)
    Case 4: RaiseEvent LinkNotify
    End Select
End Sub

Friend Property Get BoundValue() As Variant
    BoundValue = FieldOfPicture(Picture)
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Set Picture = PictureOfField(NewValue)
End Property

Friend Property Get IsContainer() As Boolean
    IsContainer = True
End Property

Friend Sub ImageSize(ByRef Wide As Long, ByRef High As Long)
    Wide = IIf(mSeenW < 1, 1, mSeenW): High = IIf(mSeenH < 1, 1, mSeenH)
End Sub

Friend Sub InkChanged()
End Sub

Friend Sub LooksChanged()
    If Handle <> 0 Then Win32.InvalidateRect Handle, 0, 1
End Sub

Friend Sub AppearanceChanged()
    FrameChanged
End Sub

Friend Sub PictureSet()
    If IsRaw Then Exit Sub
    If mAuto Then Fit
    If Handle <> 0 Then Win32.UpdateWindow Handle              ' (it is seen, and Paint comes, before Change)
    Altered
    RaiseEvent Change
End Sub

Friend Function BoxUnder(ByVal X As Long, ByVal Y As Long) As Control
    Set BoxUnder = mBoard.BoxAt(X, Y)
End Function

Friend Sub PressGone()
    mBoard.PressGone
End Sub

Friend Sub BoxGone(ByVal Address As LongLong)
    mBoard.Forget Address
End Sub

Friend Sub GroundChanged()
    If Handle <> 0 Then mBoard.Wipe True
End Sub

Friend Sub Cleared()
    If Handle <> 0 Then mBoard.Wipe False
End Sub

Friend Sub RaisePaint()
    RaiseEvent Paint
End Sub

Friend Function MouseX(ByVal Pixels As Long) As Single
    MouseX = Units.PlaceX(ToTwips(Pixels))
End Function

Friend Function MouseY(ByVal Pixels As Long) As Single
    MouseY = Units.PlaceY(ToTwips(Pixels))
End Function

' A mouse button goes down on it: it gets the focus, when Validate of the other lets it go.
Friend Function TakesPress() As Boolean
    If Not FormOf().MayLeave(Me) Then Exit Function
    TakesPress = True
    If Handle <> 0 Then If CanFocus() Then Win32.SetFocus Handle
End Function

Friend Property Get MayStandFree() As Boolean
    MayStandFree = True
End Property

Friend Property Get DockedAt() As Long
    DockedAt = mAlign
End Property

Friend Property Get DockRank() As Long
    DockRank = mRank
End Property

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    OnMessage = PictureMessage(Msg, W, L, Result)
End Function

Friend Function PictureMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim wide As Long, high As Long
    If FormOf() Is Nothing Then Exit Function
    Select Case Msg
    Case 5                                         ' WM_SIZE
        mBoard.Sized L
        wide = mSeenW: high = mSeenH
        ReadArea
        If wide <> mSeenW Or high <> mSeenH Then
            Surface.Resized mSeenW, mSeenH
            If Not FormOf().IsMaking Then RaiseEvent Resize
        End If
    Case 15                                        ' WM_PAINT
        mBoard.Paint
        PictureMessage = True
    Case 20                                        ' WM_ERASEBKGND
        If Not Surface.AutoRedraw Then Surface.Backdrop W
        Result = 1
        PictureMessage = True
    Case Else
        If ForBoard(Msg) Then PictureMessage = mBoard.Message(Msg, W, L, Result) Else PictureMessage = NativeMessage(Msg, W, L, Result)
    End Select
End Function

' ---------------------------------------------------------------- the members

' The default member is Picture.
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
    FrameChanged
End Property

Public Property Get AutoSize() As Boolean
    Ready
    AutoSize = mAuto
End Property

Public Property Let AutoSize(ByVal NewAuto As Boolean)
    Ready
    mAuto = NewAuto
    If mAuto And Not IsRaw Then Fit
End Property

' The edge of the form that it keeps to: vbAlignNone, vbAlignTop, vbAlignBottom, vbAlignLeft, vbAlignRight.
Public Property Get Align() As Integer
    Ready
    Align = mAlign
End Property

Public Property Let Align(ByVal NewAlign As Integer)
    Ready
    If NewAlign < 0 Or NewAlign > 4 Then RaiseNumber 380
    ' (on an MDI form it always keeps to an edge)
    If NewAlign = 0 And BoxAddress = FormAddress Then If FormObject(FormAddress).AlignsAll Then Exit Property
    If NewAlign <> mAlign And NewAlign <> 0 Then mRank = FormObject(FormAddress).NextDock()
    mAlign = NewAlign
    If Not IsRaw Then FormOf().DockAll
End Property

Public Property Get ClipControls() As Boolean
    Ready
    ClipControls = mClip
End Property

Public Property Let ClipControls(ByVal NewClip As Boolean)
    Ready
    mClip = NewClip
End Property

Friend Property Get PaintsAll() As Boolean
    PaintsAll = mClip
End Property
