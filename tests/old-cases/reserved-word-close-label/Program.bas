Sub Main()
  On Error Resume Next
  Dim A As Long
  Console.Show
  Open "c.txt" For Output As #1
  Close: A = 1
  Print #1, "x"
  Console.WriteLine "after " & CStr(Err.Number <> 0) & CStr(A)
End Sub
