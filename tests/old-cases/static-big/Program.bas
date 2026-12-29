Option Explicit
Sub Big()
  Static A(1 To 20000) As Long
  Static S(1 To 10000) As String
  A(20000) = A(20000) + 1
  S(10000) = S(10000) & "b"
  Console.WriteLine "Big " & A(20000) & " " & S(10000)
End Sub
Sub Main()
  Console.Show
  Big
  Big
End Sub
