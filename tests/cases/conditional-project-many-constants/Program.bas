Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If C1 = 1 Then
  Console.WriteLine "C1 is 1"
#End If
#If C25000 = 25000 Then
  Console.WriteLine "C25000 is 25000"
#End If
#If C50000 = 50000 Then
  Console.WriteLine "C50000 is 50000"
#End If
#If C50001 = 0 Then
  Console.WriteLine "C50001 is not given"
#End If
End Sub
