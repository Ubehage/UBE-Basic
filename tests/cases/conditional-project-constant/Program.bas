Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If A = -1 Then
  Console.WriteLine "A -1"
#End If
#If A = 32767 Then
  Console.WriteLine "A 32767"
#End If
#If A = -32768 Then
  Console.WriteLine "A -32768"
#End If
#If A = True Then
  Console.WriteLine "A True"
#End If
#If A & "" = "1" Then
  Console.WriteLine "A text 1"
#End If
#If (A + 32767) = 32768 Then
  Console.WriteLine "A plus no overflow"
#End If
#If ABC = 3 Then
  Console.WriteLine "ABC 3"
#End If
#If abc = 3 Then
  Console.WriteLine "abc 3"
#End If
End Sub
