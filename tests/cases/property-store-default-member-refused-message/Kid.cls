VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Kid"
Option Explicit
Public M As Long
Public VA As Variant
Public KK As Kid
Public LastJ As String

Property Get W(ByVal J As String) As Long
  W = M
End Property

Property Let W(ByVal J As String, ByVal NewV As Long)
  M = NewV
  LastJ = J
End Property

Property Get P2(ByVal I As Long) As Long
  P2 = M + I
End Property

Property Let P2(ByVal I As Long, ByVal NewV As Long)
  M = NewV * 10 + I
End Property

Property Get RK() As Kid
  Set RK = KK
End Property

Property Get Value() As Long
Attribute Value.VB_UserMemId = 0
  Value = M
End Property

Property Let Value(ByVal NewV As Long)
  M = NewV
End Property

Property Get OK(ByVal I As Long) As Kid
  Set OK = KK
End Property

Property Set OK(ByVal I As Long, ByVal NewV As Kid)
  Set KK = NewV
  M = I
End Property
