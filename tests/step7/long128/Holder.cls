VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
Private B As Byte
Private Inner As Long128
Public After As LongLong
Public Dec As Decimal
Public After2 As LongLong
Public Big As Long128

Public Property Get Value() As Long128
Attribute Value.VB_UserMemId = 0
    Value = Inner
End Property

Public Property Let Value(ByVal V As Long128)
    Inner = V
End Property
Public Function Place() As LongLong
    Place = VarPtr(Inner) Mod 16 + VarPtr(Big) Mod 16
End Function

