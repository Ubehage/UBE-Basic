VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit
Public M As Long
Public K As Kid
Public V As Variant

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

Sub Inner()
  Set K = New Kid
  K.W("q") = 6
  Me.W("z") = 2
  Console.WriteLine K.M & " " & M
End Sub

Sub MeChain()
  Set K = New Kid
  Me.K.W("m") = 3
  Console.WriteLine K.M & K.LastJ
End Sub

Property Let Q2(ByVal NewV As Long)
  M = NewV
End Property
Property Set PO(ByVal I As Long, ByVal NewV As Kid)
End Property
Sub TestPO()
  Me.PO(1) = 1
End Sub
