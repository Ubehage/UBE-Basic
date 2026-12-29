VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Thing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mValue As Long
Public Seen As String
Public Kept As Variant

Public Property Get Value() As Long
Attribute Value.VB_UserMemId = 0
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    mValue = NewValue
End Property

' What arrives in a Variant given with = and with Set.
Public Property Let Given(ByVal V As Variant)
    Seen = "Let " & TypeName(V) & VarType(V) & IsObject(V)
End Property

Public Property Set Given(ByVal V As Variant)
    Seen = "Set " & TypeName(V) & VarType(V) & IsObject(V)
End Property
