Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Dim Calls As Long
Function Make(ByVal V As Long) As TA
  On Error Resume Next
  Calls = Calls + 1
  Make.L = V
End Function
Function Fail() As TA
  Err.Raise 5
End Function
Function Main() As Long
  On Error Resume Next
  Dim V As Long
  V = 7
  With Fail()
    V = .L
    Main = Err
  End With
  Main = Main + V * 1000
End Function
