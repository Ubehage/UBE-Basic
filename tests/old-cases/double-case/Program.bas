Sub Main()
  Console.Show
  Dim L As Long
  L = 2
  Select Case L
    Case 1, 2.5
      Console.WriteLine "2.5 is 2 for a Long"
    Case Else
      Console.WriteLine "else"
  End Select
End Sub
