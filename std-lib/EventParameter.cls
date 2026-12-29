VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EventParameter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A parameter of an event (EventInfo.cls). While the event runs its value is the variable that the UserControl gave.
Option Explicit

Private mName As String
Private mAt As LongLong           ' a reference to it (VariantRefs.bas), 0 when the event is over
Private mValue As Variant

Friend Sub Start(ByVal Name As String, ByVal At As LongLong)
    mName = Name
    ' (what an ActiveX control gives by value is no variable)
    If (MemInteger(At) And 16384) = 0 Then VarCopy VarPtr(mValue), At Else mAt = At
End Sub

Friend Sub Finish()
    If mAt <> 0 Then mValue = Empty: VarCopy VarPtr(mValue), mAt
    mAt = 0
End Sub

Public Property Get Name() As String
    Name = mName
End Property

Public Property Get Value() As Variant
Attribute Value.VB_UserMemId = 0
    If mAt <> 0 Then mValue = Empty: VarCopy VarPtr(mValue), mAt
    If IsObject(mValue) Then Set Value = mValue Else Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Variant)
    If mAt <> 0 Then VarRefMove mAt, VarPtr(NewValue) Else mValue = NewValue
End Property

Public Property Set Value(ByVal NewValue As Variant)
    If mAt <> 0 Then VarRefSet mAt, VarPtr(NewValue) Else Set mValue = NewValue
End Property
