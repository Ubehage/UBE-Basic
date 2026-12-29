Function Main() As Long
  Dim D As Long
  Dim I As Long
  On Error GoTo Fail
  While 10 \ D > I
    I = I + 1
  Wend
  Main = I + 1
  Exit Function
Fail:
  D = 2
  Resume
End Function
