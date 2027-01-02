VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkCommandButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' CommandButton.
Option Explicit
Inherits GtkButtonBase
Hides DblClick Validate

Private mPressed As Boolean       ' Value: only while Click runs
Private mDefault As Boolean
Private mCancel As Boolean

Friend Sub Reset()
    ResetButton
    mDefault = False: mCancel = False: mPressed = False
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    CopyButton Other
End Sub

Friend Sub Build()
    Dim w As LongLong
    w = gtk_button_new()
    gtk_button_set_child w, MakeFace(w)
    gtk_widget_set_receives_default w, 1
    PutWidget w, True
    Listen w, "clicked", ObjPtr(Me), sgClicked
    Listen w, "mnemonic-activate", ObjPtr(Me), sgMnemonic, 8
End Sub

Friend Function BackParts() As String
    BackParts = ""
End Function

Friend Function MoreStyle() As String
    If HasOwn(3) Then MoreStyle = "background-image: none; "
End Function

Friend Property Get TakesEnter() As Boolean
    TakesEnter = True
End Property

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Select Case What
    Case sgClicked: Press
    Case sgMnemonic: If ByLetter(B <> 0) Then Press
    Case Else: Signal = ControlSignal(What, A, B, C, X, Y)
    End Select
End Function

Friend Sub Press()
    mPressed = True
    RaiseClick
    mPressed = False
End Sub

Friend Property Get IsDefault() As Boolean
    IsDefault = mDefault
End Property

Friend Property Get IsCancel() As Boolean
    IsCancel = mCancel
End Property

Friend Sub NoDefault()
    mDefault = False
End Sub

Friend Sub NoCancel()
    mCancel = False
End Sub

Public Property Get Value() As Boolean
Attribute Value.VB_UserMemId = 0
    Ready
    Value = mPressed
End Property

Public Property Let Value(ByVal NewValue As Boolean)
    Ready
    If NewValue Then Press
End Property

Public Property Get Default() As Boolean
    Ready
    Default = mDefault
End Property

Public Property Let Default(ByVal NewDefault As Boolean)
    Dim old As GtkControl
    Ready
    If NewDefault = mDefault Then Exit Property
    If NewDefault Then
        Set old = FormOf().DefaultButton
        If Not old Is Nothing Then old.NoDefault
    End If
    mDefault = NewDefault
    If Not FormOf().IsMaking Then FormOf().ShowDefaults
End Property

Public Property Get Cancel() As Boolean
    Ready
    Cancel = mCancel
End Property

Public Property Let Cancel(ByVal NewCancel As Boolean)
    Dim old As GtkControl
    Ready
    If NewCancel Then
        Set old = FormOf().CancelButton
        If Not old Is Nothing Then old.NoCancel
    End If
    mCancel = NewCancel
End Property
