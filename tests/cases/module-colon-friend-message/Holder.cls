VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
Public M As Long
Public K As Kid
Public V As Variant
Dim X As Long: Friend Sub F()
End Sub

Property Let W(ByVal J As String, ByVal NewV As Long)
  M = (NewV + 1000)
End Property

Property Get P2(ByVal I As Long) As Long
  P2 = M
End Property

Property Let P2(ByVal I As Long, ByVal NewV As Long)
  M = NewV * 10 + I
End Property

Sub SelfTest()
  Me.P2(3) = 4
  Console.WriteLine "me " & M
End Sub



Property Let Q2(ByVal NewV As Long)
  M = NewV
End Property
