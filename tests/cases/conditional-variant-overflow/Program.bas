Attribute VB_Name = "Program"
Option Explicit
#Const A = 2147483647
Sub Main()
  Console.Show
#If A + 1 = 2147483648# Then
  Console.WriteLine "variant promote to double"
#End If
#If A * A > 0 Then
  Console.WriteLine "big product"
#End If
End Sub
