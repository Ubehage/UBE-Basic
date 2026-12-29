Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Dim Calls As Long
Dim M As TA
Function Make(ByVal V As Long) As TA
  Calls = Calls + 1
  Make.L = V
End Function
Sub Fill(R As TA)
  With R
    .L = 30
  End With
End Sub
Function Main() As Long
  Fill M
  With M
    .B = 12
    Main = .L + .B
  End With
End Function
