VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkCheckBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' CheckBox. Value: 0 no, 1 yes, 2 grayed. Style 1: a button that stays down.
Option Explicit
Inherits GtkButtonBase
Shows DataSource DataField DataMember DataChanged DataFormat
Hides DblClick

Private mValue As Long
Private mStyle As Long
Private mAlign As Long
Private mQuiet As Boolean

Friend Property Get BoundValue() As Variant
    If mValue = 2 Then BoundValue = Null Else BoundValue = CInt(mValue)
End Property

' (Null: it is gray.)
Friend Property Let BoundValue(ByVal NewValue As Variant)
    If IsNull(NewValue) Then
        Value = 2
    ElseIf VarType(NewValue) = vbInteger Or VarType(NewValue) = vbLong Or VarType(NewValue) = vbByte Then
        If NewValue >= 0 And NewValue <= 2 Then Value = NewValue Else Value = 1
    Else
        Value = -CLng(CBool(NewValue))
    End If
End Property

Friend Property Get ClickAlters() As Boolean
    ClickAlters = True
End Property

Friend Sub Reset()
    ResetButton
    mValue = 0: mStyle = 0: mAlign = 0
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkCheckBox
    CopyButton Other
    Set o = Other
    mValue = o.Value: mStyle = o.Style: mAlign = o.Alignment
End Sub

Friend Sub Build()
    Dim w As LongLong
    If mStyle = 1 Then
        w = gtk_toggle_button_new()
        gtk_button_set_child w, MakeLabel(0.5)
    Else
        w = gtk_check_button_new()
        MakeLabel 0, w
    End If
    PutWidget w, True
    If mAlign = 1 And mStyle = 0 Then gtk_widget_set_direction w, 2
    PutValue
    Listen w, "toggled", ObjPtr(Me), sgToggled
End Sub

Private Sub PutValue()
    If Widget = 0 Then Exit Sub
    mQuiet = True
    If mStyle = 1 Then
        gtk_toggle_button_set_active Widget, IIf(mValue <> 0, 1, 0)
    Else
        gtk_check_button_set_active Widget, IIf(mValue = 1, 1, 0)
        gtk_check_button_set_inconsistent Widget, IIf(mValue = 2, 1, 0)
    End If
    mQuiet = False
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    If What <> sgToggled Then Signal = ControlSignal(What, A, B, C, X, Y): Exit Function
    If mQuiet Then Exit Function
    If mValue = 0 Then mValue = 1 Else mValue = 0               ' (as in VB6 a grayed one is empty after a click)
    PutValue
    RaiseClick
End Function

Public Property Get Value() As Integer
Attribute Value.VB_UserMemId = 0
    Ready
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Integer)
    Ready
    If NewValue < 0 Or NewValue > 2 Then RaiseNumber 380
    If NewValue = mValue Then Exit Property
    mValue = NewValue
    If IsRaw Then Exit Property
    PutValue
    RaiseClick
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
