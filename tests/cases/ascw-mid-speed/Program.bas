Declare Function GetTickCount Lib "kernel32" () As Long
Sub Main()
  On Error Resume Next
  Dim S As String
  Dim I As Long
  Dim Sum As Long
  Dim T As Long
  Console.Show
  S = String$(120, "a") & "Hello"
  T = GetTickCount()
  For I = 1 To 20000000
    Sum = ((Sum + AscW(Mid$(S, ((I And 127) + 1), 1))) And 1023)
  Next I
  T = (GetTickCount() - T)
  If (T < 500) Then Console.WriteLine "fast " & Sum Else Console.WriteLine "slow " & Sum & " " & T & " ms"
End Sub
