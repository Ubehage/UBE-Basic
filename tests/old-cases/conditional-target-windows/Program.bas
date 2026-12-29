Option Explicit
#If Linux Then
Sub Main()
  Console.WriteLine "Linux"
End Sub
#ElseIf Win64 Then
Sub Main()
  Console.WriteLine "Windows" Junk
End Sub
#End If
