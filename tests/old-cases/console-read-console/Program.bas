Function Main() As Long
  On Error Resume Next
  Console.Show
  Dim S As String
  Console.WriteText "Name: "
  S = Console.ReadLine()
  Console.WriteLine "Hello, " & S & " (" & Len(S) & ")"
  S = Console.ReadLine()
  Console.WriteLine "[" & S & "]"
  If Console.AtEnd() Then Console.WriteLine "end"
  S = "kept"
  S = Console.ReadLine()
  Main = Err.Number
End Function
