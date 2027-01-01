VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkLabel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Label. It cannot have the focus; the letter with a line below it gives that to the next control.
Option Explicit
Inherits GtkControl
Shows DataSource DataField DataMember DataChanged DataFormat
Hides OLEDragMode
Hides KeyDown KeyPress KeyUp GotFocus LostFocus Validate CausesValidation SetFocus TabStop

Public Event Change()

Private mText As String
Private mAlign As Long
Private mAuto As Boolean
Private mBackStyle As Long
Private mBorder As Long
Private mWraps As Boolean
Private mMnemonic As Boolean

Friend Property Get BoundValue() As Variant
    BoundValue = mText
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Caption = TextOfField(NewValue)
End Property

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mText = "": mAlign = 0: mAuto = False: mBackStyle = 1: mBorder = 0: mWraps = False: mMnemonic = True
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkLabel
    CopyControl Other
    Set o = Other
    mText = o.Caption: mAlign = o.Alignment: mAuto = o.AutoSize: mBackStyle = o.BackStyle: mBorder = o.BorderStyle: mWraps = o.WordWrap: mMnemonic = o.UseMnemonic
End Sub

Friend Property Get IsLight() As Boolean
    IsLight = True
End Property

Friend Property Get TakesFocus() As Boolean
End Property

Friend Property Get ClicksItself() As Boolean
    ClicksItself = True
End Property

Friend Sub Build()
    Dim w As LongLong
    w = gtk_label_new(0)
    gtk_label_set_yalign w, 0
    gtk_label_set_wrap_mode w, 2
    PutWidget w, False
    Listen w, "mnemonic-activate", ObjPtr(Me), sgMnemonic, 1
    PutText
End Sub

Private Sub PutText()
    If Widget = 0 Then Exit Sub
    gtk_label_set_wrap Widget, IIf(mAuto And Not mWraps, 0, 1)
    gtk_label_set_xalign Widget, Choose(mAlign + 1, 0, 1, 0.5)
    gtk_label_set_justify Widget, mAlign
    If mMnemonic Then gtk_label_set_text_with_mnemonic Widget, U(Underlined(mText)) Else gtk_label_set_text Widget, U(mText & "")
    InkChanged
End Sub

' AutoSize: as large as its text; with WordWrap it keeps its width.
Friend Sub InkChanged()
    Dim w As Long, h As Long, n As Long
    If Widget = 0 Or Not mAuto Or IsRaw Then Exit Sub
    If mWraps Then
        w = UnitsOf(TwipsWidth)
    Else
        gtk_widget_measure Widget, 0, -1, VarPtr(n), VarPtr(w), 0, 0
    End If
    gtk_widget_measure Widget, 1, IIf(mWraps, w, -1), VarPtr(n), VarPtr(h), 0, 0
    PutSize TwipsLeft, TwipsTop, IIf(mWraps, TwipsWidth, TwipsOf(w)), TwipsOf(h)
End Sub

Friend Function MoreStyle() As String
    If mBorder = 1 Then MoreStyle = "border: 1px solid alpha(currentColor, 0.5); "
    If mBackStyle = 0 Then MoreStyle = MoreStyle & "background: none; "
End Function

Friend Function BackParts() As String
    If mBackStyle = 0 Then BackParts = " none"
End Function

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    If What = sgMnemonic Then FormOf().FocusAfter Me: Signal = 1 Else Signal = ControlSignal(What, A, B, C, X, Y)
End Function

Public Property Get Caption() As String
Attribute Caption.VB_UserMemId = 0
    Ready
    Caption = mText
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    If NewCaption = mText Then Exit Property
    mText = NewCaption
    If IsRaw Then Exit Property
    PutText
    Altered
    RaiseEvent Change
End Property

Public Property Get Alignment() As Integer
    Ready
    Alignment = mAlign
End Property

Public Property Let Alignment(ByVal NewAlignment As Integer)
    Ready
    If NewAlignment < 0 Or NewAlignment > 2 Then RaiseNumber 380
    mAlign = NewAlignment
    PutText
End Property

Public Property Get AutoSize() As Boolean
    Ready
    AutoSize = mAuto
End Property

Public Property Let AutoSize(ByVal NewValue As Boolean)
    Ready
    mAuto = NewValue
    PutText
End Property

Public Property Get BackStyle() As Integer
    Ready
    BackStyle = mBackStyle
End Property

Public Property Let BackStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mBackStyle = NewStyle
    LooksChanged
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mBorder = NewStyle
    LooksChanged
End Property

Public Property Get WordWrap() As Boolean
    Ready
    WordWrap = mWraps
End Property

Public Property Let WordWrap(ByVal NewValue As Boolean)
    Ready
    mWraps = NewValue
    PutText
End Property

Public Property Get UseMnemonic() As Boolean
    Ready
    UseMnemonic = mMnemonic
End Property

Public Property Let UseMnemonic(ByVal NewValue As Boolean)
    Ready
    mMnemonic = NewValue
    PutText
End Property
