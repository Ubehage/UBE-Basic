Option Explicit
Sub Main()
  Console.Show
#If Win32 Then
  Console.WriteLine "Win32 on"
#Else
  Console.WriteLine "Win32 off"
#End If
#If UBE Then
  Console.WriteLine "UBE on"
#Else
  Console.WriteLine "UBE off"
#End If
#If Wide = -40000 Then
  Console.WriteLine "Wide -40000"
#End If
End Sub
