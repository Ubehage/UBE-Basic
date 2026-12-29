Function Main() As Long
  Console.Show
  Console.WriteLine "caf" & ChrW$(233)
  Console.WriteLine ChrW$(&H20AC) & " " & ChrW$(&H7FF) & ChrW$(&H800) & ChrW$(&HFFFF)
  Console.WriteLine ChrW$(&HD83D) & ChrW$(&HDE00)
  Console.WriteLine "lone " & ChrW$(&HD83D) & "x" & ChrW$(&HDE00) & ChrW$(&HD83D)
  Console.WriteLine ChrW$(0) & ChrW$(127) & ChrW$(128)
End Function
