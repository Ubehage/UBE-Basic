Declare Function NoDll Lib "nosuchlibrary" () As Long
Function Main() As Long
  On Error Resume Next
  Dim X As Long
  Dim I As Long
  For I = 1 To 2
    X = NoDll()
    If Err.Number = 53 Then Main = Main + 53
    Err.Clear
  Next I
End Function
