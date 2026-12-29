Declare Function NoDll Lib "nosuchlibrary" () As Long
Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  X = NoDll()
  Main = Main + 1
  Exit Function
Fail:
  Main = Err.Number
  Resume Next
End Function
