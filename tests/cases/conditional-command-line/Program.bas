Option Explicit
Sub Main()
  Console.Show
#If Debug = 1 Then
  Console.WriteLine "Debug is 1"
#End If
#If Level = -2 Then
  Console.WriteLine "Level is -2"
#End If
#If Big = 9223372036854775807 Then
  Console.WriteLine "Big is the largest LongLong"
#End If
#If Unset = 0 Then
  Console.WriteLine "Unset is 0"
#End If
End Sub
