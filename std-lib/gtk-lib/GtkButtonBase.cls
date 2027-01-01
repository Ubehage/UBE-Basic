VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkButtonBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What GtkCommandButton, GtkCheckBox and GtkOptionButton share: the caption, which is a label of GTK that breaks its lines, and with Style 1 pictures: the text
' stands at the bottom then, the picture in the middle of what is left. A picture that has no room there is made smaller.
Option Explicit
Inherits GtkControl
Hides OLEDragMode

Private mText As String
Private mLabel As LongLong
Private mStyle As Long            ' 1: with pictures
Private mView As LongLong         ' GTK's picture, 0 when nothing was set
Private mPicture As StdPicture
Private mDown As StdPicture       ' DownPicture
Private mOff As StdPicture        ' DisabledPicture
Private mMask As Long             ' MaskColor
Private mMasked As Boolean        ' UseMaskColor

Friend Sub ResetButton()
    ResetShared vbButtonText, vbButtonFace
    mText = "": mStyle = 0: mMask = &HC0C0C0: mMasked = False
    Set mPicture = NoPicture(): Set mDown = mPicture: Set mOff = mPicture
End Sub

Friend Sub CopyButton(ByVal Other As GtkControl)
    Dim o As GtkButtonBase
    CopyControl Other
    Set o = Other
    mText = o.Caption: mStyle = o.Style: mMask = o.MaskColor: mMasked = o.UseMaskColor
    Set mPicture = o.Picture: Set mDown = o.DownPicture: Set mOff = o.DisabledPicture
End Sub

' Button 0: a new one; else the check button that has it.
Friend Function MakeLabel(ByVal XAlign As Single, Optional ByVal Button As LongLong) As LongLong
    If Button = 0 Then
        mLabel = gtk_label_new(0)
    Else
        gtk_check_button_set_label Button, U("x")
        mLabel = gtk_widget_get_last_child(Button)
    End If
    gtk_label_set_wrap mLabel, 1
    gtk_label_set_wrap_mode mLabel, 2
    gtk_label_set_xalign mLabel, XAlign
    If XAlign = 0.5 Then gtk_label_set_justify mLabel, 2
    PutText
    MakeLabel = mLabel
End Function

' Alt with its underlined letter: it gets the focus, when Validate of the control that has it agrees. True: it is clicked too; Shared: others have the same
' letter, and they get only the focus, one after the other.
Friend Function ByLetter(ByVal IsShared As Boolean) As Boolean
    If Not IsOn Then Exit Function
    If Not FormOf().MayLeave(Me) Then Exit Function
    If Widget = 0 Then Exit Function
    TakeFocus
    ByLetter = Widget <> 0 And Not IsShared
End Function

' What stands on a button with nothing but its caption, or with pictures too.
Friend Function MakeFace(ByVal Button As LongLong) As LongLong
    If mStyle = 0 Then MakeFace = MakeLabel(0.5): Exit Function
    MakeFace = gtk_box_new(1, 0)
    mView = gtk_picture_new()
    gtk_widget_set_halign mView, 3                               ' GTK_ALIGN_CENTER: its own size, or smaller when there is less room
    gtk_widget_set_valign mView, 3
    gtk_widget_set_vexpand mView, 1
    gtk_box_append MakeFace, mView
    gtk_box_append MakeFace, MakeLabel(0.5)
    Listen Button, "state-flags-changed", ObjPtr(Me), sgState, 1
    ShowFace
End Function

' The picture for the state that it has.
Friend Sub ShowFace()
    Dim p As StdPicture, t As LongLong, f As Long
    If mView = 0 Then Exit Sub
    If Widget <> 0 Then f = gtk_widget_get_state_flags(Widget)
    Set p = mPicture
    If Not IsOn Then
        If Not mOff.IsEmpty Then Set p = mOff
    ElseIf (f And 2049) <> 0 Then                                 ' GTK_STATE_FLAG_ACTIVE, GTK_STATE_FLAG_CHECKED
        If Not mDown.IsEmpty Then Set p = mDown
    End If
    gtk_widget_set_opacity mView, IIf(Not IsOn And mOff.IsEmpty, 0.5, 1)
    If ObjPtr(p) = mSeen Then Exit Sub
    mSeen = ObjPtr(p)
    t = TextureOfPicture(p, p.PixW, p.PixH, IIf(mMasked, RealColor(mMask), -1))
    gtk_picture_set_paintable mView, t
    gtk_widget_set_visible mView, IIf(t <> 0, 1, 0)
    If t <> 0 Then g_object_unref t
    PutText
End Sub

Private mSeen As LongLong         ' the picture that is seen

' Another picture or color.
Private Sub FaceChanged()
    mSeen = 0
    ShowFace
End Sub

Private Sub PutText()
    If mLabel = 0 Then Exit Sub
    gtk_label_set_text_with_mnemonic mLabel, U(Underlined(mText))
    ' (under a picture an empty text takes no room; without one the text is in the middle of all)
    If mView <> 0 Then gtk_widget_set_visible mLabel, IIf(mText <> "", 1, 0): gtk_widget_set_vexpand mLabel, 1 - gtk_widget_get_visible(mView)
End Sub

Friend Sub Ended()
    LabelGone
End Sub

Friend Sub LabelGone()
    mLabel = 0: mView = 0: mSeen = 0
End Sub

Public Property Get Style() As Integer
    Ready
    Style = mStyle
End Property

Friend Property Get OwnStyle() As Long
    OwnStyle = mStyle
End Property

Friend Function TakeDesign(ByVal Name As String, ByRef Value As Variant) As Boolean
    If Name = "style" Then Style = Value: TakeDesign = True
End Function

Friend Property Let Style(ByVal NewStyle As Integer)
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mStyle = NewStyle
End Property

Public Property Get Picture() As StdPicture
    Ready
    Set Picture = mPicture
End Property

Public Property Set Picture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mPicture = NoPicture() Else Set mPicture = NewPicture.Still()
    FaceChanged
End Property

Public Property Let Picture(ByVal NewPicture As StdPicture)
    Set Picture = NewPicture
End Property

Public Property Get DownPicture() As StdPicture
    Ready
    Set DownPicture = mDown
End Property

Public Property Set DownPicture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mDown = NoPicture() Else Set mDown = NewPicture.Still()
    FaceChanged
End Property

Public Property Let DownPicture(ByVal NewPicture As StdPicture)
    Set DownPicture = NewPicture
End Property

Public Property Get DisabledPicture() As StdPicture
    Ready
    Set DisabledPicture = mOff
End Property

Public Property Set DisabledPicture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mOff = NoPicture() Else Set mOff = NewPicture.Still()
    FaceChanged
End Property

Public Property Let DisabledPicture(ByVal NewPicture As StdPicture)
    Set DisabledPicture = NewPicture
End Property

Public Property Get MaskColor() As Long
    Ready
    MaskColor = mMask
End Property

Public Property Let MaskColor(ByVal NewColor As Long)
    Ready
    CheckColor NewColor
    mMask = NewColor
    FaceChanged
End Property

Public Property Get UseMaskColor() As Boolean
    Ready
    UseMaskColor = mMasked
End Property

Public Property Let UseMaskColor(ByVal NewUse As Boolean)
    Ready
    mMasked = NewUse
    FaceChanged
End Property

Public Property Get Caption() As String
    Ready
    Caption = mText
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    mText = NewCaption
    PutText
End Property
