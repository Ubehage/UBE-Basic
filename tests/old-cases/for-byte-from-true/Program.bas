Option Explicit

Sub Main()
  Dim B As Byte
  Dim N As Long
  Dim T As Boolean
  Console.Show
  On Error Resume Next
  B = True
  Console.WriteLine "store " & B & " " & Err.Number
  Err.Clear
  Console.WriteLine "cbyte " & CByte(True) & " " & Err.Number
  Err.Clear
  N = 0
  For B = True To 250 Step -1
    N = N + 1
  Next B
  Console.WriteLine "down " & N & " " & B & " " & Err.Number
  Err.Clear
  N = 0
  For B = 250 To True
    N = N + 1
  Next B
  Console.WriteLine "up " & N & " " & B & " " & Err.Number
  Err.Clear
  T = True
  N = 0
  For B = T To 253 Step -1
    N = N + 1
  Next B
  Console.WriteLine "var " & N & " " & B & " " & Err.Number
  Err.Clear
  N = 0
  For B = False To 2
    N = N + 1
  Next B
  Console.WriteLine "false " & N & " " & B & " " & Err.Number
End Sub
