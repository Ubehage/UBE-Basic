' Linux's version: Linux has no console windows (Option Console and a windowed program are the same there,
' LANGUAGE.md "Linux"), so what is left is that the standard output given to the program (a pipe here) serves every
' Show: the first, one after Close, one after Set Console = Nothing, and a New Console's. Each writes a line, and each
' step that gives no error adds its number, so Main is 1 + 4 + 16 + 64 = 85 as on Windows.
Function Main() As Long
  Dim R As Long
  Dim C As Console
  On Error Resume Next
  Console.Show
  Console.WriteLine "in a window"
  If (Err.Number = 0) Then R = (R + 1)
  Console.Close
  Console.Show
  Console.WriteLine "after Close"
  If (Err.Number = 0) Then R = (R + 4)
  Set Console = Nothing
  Console.Show
  Console.WriteLine "after Nothing"
  If (Err.Number = 0) Then R = (R + 16)
  Set C = New Console
  C.Show
  C.WriteLine "a new Console"
  Set C = Nothing
  If (Err.Number = 0) Then R = (R + 64)
  Main = R
End Function
