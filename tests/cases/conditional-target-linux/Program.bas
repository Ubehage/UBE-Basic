Option Explicit
#If Win64 Then
Sub Main()
  Console.WriteLine "Windows"
End Sub
#ElseIf Linux Then
Sub Main()
  Console.WriteLine "Linux" Junk
End Sub
#End If
