Private Declare Function GetConsoleWindow Lib "kernel32" () As LongPtr

Function Main() As Long
  Dim R As Long
  Dim C As Console
  If (GetConsoleWindow() = 0) Then R = (R + 1)
  Console.Show
  If (GetConsoleWindow() <> 0) Then R = (R + 2)
  Console.WriteLine "in a window"
  Console.Close
  If (GetConsoleWindow() = 0) Then R = (R + 4)
  Console.Show
  If (GetConsoleWindow() <> 0) Then R = (R + 8)
  Set Console = Nothing
  If (GetConsoleWindow() = 0) Then R = (R + 16)
  Set C = New Console
  C.Show
  If (GetConsoleWindow() <> 0) Then R = (R + 32)
  Set C = Nothing
  If (GetConsoleWindow() = 0) Then R = (R + 64)
  Main = R
End Function
