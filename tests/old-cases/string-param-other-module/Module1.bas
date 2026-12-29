Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Dim S As String
  S = "Ann"
  If Module2.Greet(S) = "Hello, Ann" Then Main = Main + 1
  If Greet("Bo") = "Hello, Bo" Then Main = Main + 2
End Function
