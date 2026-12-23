Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If C1 = -1 Then
  Console.WriteLine "C1 is -1"
#End If
#If C2500 = -2500 Then
  Console.WriteLine "C2500 is -2500"
#End If
#If C2501 = 2501 Then
  Console.WriteLine "C2501 is 2501"
#End If
#If C20000 = 20000 Then
  Console.WriteLine "C20000 is 20000"
#End If
End Sub
