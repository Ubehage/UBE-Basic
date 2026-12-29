Option Explicit
Function Str(ByVal N As Long) As String
  Str = "own" & N
End Function
Sub Main()
  Console.WriteLine Str$(8)
End Sub
