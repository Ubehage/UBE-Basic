Function Main() As Long
  If ChrW$(65) = "A" And (ChrW(97) & ChrW$(98)) = "ab" And Len(ChrW$(0)) = 1 And AscW(ChrW$(0)) = 0 And Err.Number = 0 Then Main = 1
End Function
