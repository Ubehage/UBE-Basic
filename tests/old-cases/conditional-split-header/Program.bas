Attribute VB_Name = "Program"
Option Explicit
#Const Big = 1
#If Big Then
Function F(ByVal X As Long) As Long
#Else
Function F(ByVal X As Integer) As Long
#End If
  F = X * 2
End Function
Sub Main()
  Console.Show
  Console.WriteLine CStr(F(21))
End Sub
