Function Main() As Long
  On Error Resume Next
  Console.Show
  Dim B As Byte
  Dim L As Long
  Dim K As String
  L = 300
  B = L
  Console.WriteLine Err.Number
  Console.WriteLine "after"
  K = Console.InKey()
  Main = Err.Number
End Function
