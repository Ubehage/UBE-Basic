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
  Calls = Calls + 1
  Make.L = V
End Function
Function Main() As Long
  Dim X As TA, I As Long
  For I = 1 To 3
    With X
      If I = 2 Then Exit For
      .L = I
    End With
  Next I
  Main = X.L * 1000 + I * 100
  Do
    With X
      .L = 77
      Exit Do
    End With
  Loop
  Main = Main + X.L
End Function
