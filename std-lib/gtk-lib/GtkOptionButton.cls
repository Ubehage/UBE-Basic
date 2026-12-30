VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkOptionButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' OptionButton: of those on the same form, frame or picture box one is on.
Option Explicit
Inherits GtkButtonBase

Private mOnNow As Boolean
Private mStyle As Long
Private mAlign As Long
Private mQuiet As Boolean

Friend Sub Reset()
    ResetButton
    mOnNow = False: mStyle = 0: mAlign = 0
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkOptionButton
    CopyButton Other
    Set o = Other
    mStyle = o.Style: mAlign = o.Alignment
End Sub

Friend Sub Build()
    Dim w As LongLong, other As GtkOptionButton
    If mStyle = 1 Then
        w = gtk_toggle_button_new()
        gtk_button_set_child w, MakeLabel(0.5)
        Set other = Another(False)
        If Not other Is Nothing Then gtk_toggle_button_set_group w, other.Widget
    Else
        w = gtk_check_button_new()
        MakeLabel 0, w
        Set other = Another(False)
        ' (alone it would look like a check box: a hidden one makes it a group)
        If other Is Nothing Then mPartner = g_object_ref_sink(gtk_check_button_new()): gtk_check_button_set_group w, mPartner _
            Else gtk_check_button_set_group w, other.Widget
    End If
    PutWidget w, True
    If mAlign = 1 And mStyle = 0 Then gtk_widget_set_direction w, 2
    If mOnNow Then TurnOn False
    Listen w, "toggled", ObjPtr(Me), sgToggled
End Sub

Private mPartner As LongLong

Friend Sub Ended()
    LabelGone
    If mPartner <> 0 Then g_object_unref mPartner
    mPartner = 0
End Sub

' Another one of its group with a widget; IsSet: the one that is on.
Private Function Another(ByVal IsSet As Boolean) As GtkOptionButton
    Dim c As GtkControl, o As GtkOptionButton
    For Each c In FormOf().Items
        If c.BoxAddress = BoxAddress And Not c Is Me And c.Widget <> 0 Then
            If TypeOf c Is GtkOptionButton Then
                Set o = c
                If (IsSet And o.OnNow) Or (Not IsSet And o.Style = mStyle) Then Set Another = o: Exit Function
            End If
        End If
    Next
End Function

Friend Property Get OnNow() As Boolean
    OnNow = mOnNow
End Property

' Tab goes to the one that is on, if there is one.
Friend Property Get StopsTab() As Boolean
    If mOnNow Then StopsTab = OwnStop Else If OwnStop Then StopsTab = Another(True) Is Nothing
End Property

Friend Sub TurnOff()
    mOnNow = False
    PutValue
End Sub

Private Sub PutValue()
    If Widget = 0 Then Exit Sub
    mQuiet = True
    If mStyle = 1 Then gtk_toggle_button_set_active Widget, -CLng(mOnNow) Else gtk_check_button_set_active Widget, -CLng(mOnNow)
    mQuiet = False
End Sub

Private Sub TurnOn(ByVal Told As Boolean)
    Dim o As GtkOptionButton
    Set o = Another(True)
    If Not o Is Nothing Then o.TurnOff
    mOnNow = True
    PutValue
    If Told Then RaiseClick
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    If What <> sgToggled Then Signal = ControlSignal(What, A, B, C, X, Y): Exit Function
    Dim on_ As Long
    If mQuiet Then Exit Function
    If mStyle = 1 Then on_ = gtk_toggle_button_get_active(Widget) Else on_ = gtk_check_button_get_active(Widget)
    If on_ <> 0 And Not mOnNow Then TurnOn True
    If on_ = 0 And mOnNow Then If Another(False) Is Nothing Then PutValue           ' (a click on a button that is alone)
End Function

Public Property Get Value() As Boolean
Attribute Value.VB_UserMemId = 0
    Ready
    Value = mOnNow
End Property

Public Property Let Value(ByVal NewValue As Boolean)
    Ready
    If NewValue = mOnNow Then Exit Property
    If IsRaw Then mOnNow = NewValue: Exit Property
    If NewValue Then TurnOn True Else TurnOff
End Property

Public Property Get Style() As Integer
    Ready
    Style = mStyle
End Property

Friend Property Let Style(ByVal NewStyle As Integer)
    mStyle = NewStyle
End Property

Public Property Get Alignment() As Integer
    Ready
    Alignment = mAlign
End Property

Public Property Let Alignment(ByVal NewAlignment As Integer)
    Ready
    If NewAlignment < 0 Or NewAlignment > 1 Then RaiseNumber 380
    mAlign = NewAlignment
    If Widget <> 0 And mStyle = 0 Then gtk_widget_set_direction Widget, IIf(mAlign = 1, 2, 1)
End Property
