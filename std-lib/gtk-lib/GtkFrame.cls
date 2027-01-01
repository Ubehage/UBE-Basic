VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Frame: a box with a caption that others stand on. Their places count from its corner.
Option Explicit
Inherits GtkControl
Hides OLEDragMode
Hides GotFocus LostFocus KeyDown KeyPress KeyUp Validate CausesValidation SetFocus TabStop

Private mText As String
Private mBorder As Long
Private mLine As LongLong         ' GTK's frame, below all that stands here
Private mLabel As LongLong
Private mScales As Scales

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mText = "": mBorder = 1
    Set mScales = New Scales
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkFrame
    CopyControl Other
    Set o = Other
    mText = o.Caption: mBorder = o.BorderStyle
End Sub

Friend Function InkPart() As String
    InkPart = " > frame > label"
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

Friend Property Get TakesFocus() As Boolean
End Property

Friend Property Get ClicksItself() As Boolean
    ClicksItself = True
End Property

Friend Sub Build()
    Dim w As LongLong
    w = gtk_box_new(0, 0)
    MakeArea w, ObjPtr(Me), sgPlaces
    mLine = gtk_frame_new(0)
    gtk_widget_set_can_target mLine, 0
    gtk_box_append w, mLine
    PutWidget w, False
    FloorIs w, mLine
    PutText
End Sub

Friend Sub Ended()
    mLine = 0: mLabel = 0
End Sub

Private Sub PutText()
    If mLine = 0 Then Exit Sub
    If mText <> "" And mBorder = 1 Then
        If mLabel = 0 Then mLabel = gtk_label_new(0): gtk_frame_set_label_widget mLine, mLabel
        gtk_label_set_text_with_mnemonic mLabel, U(Underlined(mText))
    End If
    If mLabel <> 0 Then gtk_widget_set_visible mLabel, IIf(mText = "", 0, 1)
    gtk_widget_set_visible mLine, mBorder
End Sub

Friend Sub PutPlaces(ByVal What As GtkSignals, ByVal Wide As Long, ByVal High As Long)
    Dim c As GtkControl
    If What = sgCell Then PutAt Widget, 0, 0, Wide, High: Exit Sub
    PutAt mLine, 0, 0, Wide, High
    For Each c In FormOf().Items
        If c.BoxAddress = ObjPtr(Me) Then c.PutCell
    Next
End Sub

Public Property Get Caption() As String
Attribute Caption.VB_UserMemId = 0
    Ready
    Caption = mText
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    mText = NewCaption
    PutText
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mBorder = NewStyle
    PutText
End Property
