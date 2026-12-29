Dim M() As Long
Dim E1 As Long
Dim E2 As Long
Dim E3 As Long

Sub G(X As Long)
  On Error Resume Next
  ReDim M(5)
  E1 = Err
  Err.Clear
  ReDim Preserve M(200)
  E2 = Err
  Err.Clear
  Erase M
  E3 = Err
  X = 7
End Sub

Function Main() As Long
  On Error Resume Next
  ReDim M(100000)
  M(1) = 1
  G M(1)
  If (UBound(M) <> 100000) Then
    Main = 1
    Exit Function
  End If
  Main = (((((E1 * 100) + E2) * 100) + E3) * 100) + M(1)
End Function