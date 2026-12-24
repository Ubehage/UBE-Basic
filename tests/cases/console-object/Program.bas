Sub Main()
  On Error Resume Next
  Dim C As New Console
  Dim X As Object
  Dim S As String
  Console.WriteLine "not shown"
  Console.Show
  Console.WriteLine "before show: " & Err.Number
  Err.Clear
  Console.WriteLine "type " & TypeName(Console) & " " & TypeName(C)
  C.WriteLine "C not shown"
  Console.WriteLine "C: " & Err.Number
  Err.Clear
  C.Show
  C.WriteLine "C shown"
  Set X = New Console
  X.Show
  X.WriteText "late "
  X.WriteLine "object"
  Console.Close
  Console.WriteLine "closed"
  S = "kept"
  S = Console.ReadLine()
  C.WriteLine "after close: " & Err.Number & " " & S
  Err.Clear
  Console.Show
  Console.WriteLine "read " & Console.ReadLine()
  Console.WriteLine "end " & Console.AtEnd()
  Console.Color 99, 0
  Console.WriteLine "color: " & Err.Number
  Err.Clear
  Set Console = Nothing
  Console.WriteLine "new object"
  C.WriteLine "nothing: " & Err.Number
  Err.Clear
  Console.Show
  Console.WriteLine "shown again"
  Console.WriteLine Text:="named"
End Sub
