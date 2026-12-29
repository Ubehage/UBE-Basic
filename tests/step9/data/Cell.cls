VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mValue As Variant

Public Property Get Value() As Variant
    Value = mValue
End Property

' A number stays a number.
Public Property Let Value(ByVal NewValue As Variant)
    If VarType(mValue) = vbLong Then mValue = CLng(NewValue) Else mValue = NewValue
End Property
