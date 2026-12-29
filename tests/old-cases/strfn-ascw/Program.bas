Function Main() As Long
  If AscW("a") <> 97 Or AscW("ab") <> 97 Or AscW("A") + 1 <> 66 Then Exit Function
  If AscW(ChrW$(65535)) <> 65535 Or AscW(ChrW$(-1)) <> 65535 Or AscW(ChrW$(-32768)) <> 32768 Then Exit Function
  If Err.Number = 0 Then Main = 1
End Function
