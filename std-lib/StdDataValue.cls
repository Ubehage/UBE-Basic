VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StdDataValue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What the events Format and UnFormat of a StdDataFormat get: the value, which they may change, and the control.
Option Explicit

Private mValue As Variant
Private mTarget As Object

Public Property Get Value() As Variant
Attribute Value.VB_UserMemId = 0
    If IsObject(mValue) Then Set Value = mValue Else Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Variant)
    mValue = NewValue
End Property

Public Property Set Value(ByVal NewValue As Variant)
    Set mValue = NewValue
End Property

Public Property Get TargetObject() As Object
    Set TargetObject = mTarget
End Property

Public Property Set TargetObject(ByVal NewTarget As Object)
    Set mTarget = NewTarget
End Property
