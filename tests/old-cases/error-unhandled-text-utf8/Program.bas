'A description beyond ASCII reaches standard error as UTF-8 when the error ends the program.
Sub Main()
  Err.Raise 1000, , "Gr" & ChrW(252) & ChrW(223) & "e " & ChrW(8364) & " " & ChrW(&H4E2D)
End Sub
