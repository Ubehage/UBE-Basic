Private Type Holder
  Count As Long
  Data() As Byte
End Type

Private Sub Fill(B() As Byte)
  On Error Resume Next
  B = "xy"
End Sub

Function Main() As Long
  On Error Resume Next
  Dim C() As Byte
  Dim F(0 To 3) As Byte
  Dim H As Holder
  Fill C
  If (UBound(C) <> 3) Or (C(2) <> 121) Then Exit Function
  H.Data = "z"
  If (UBound(H.Data) <> 1) Or (H.Data(0) <> 122) Then Exit Function
  F(2) = 5
  Fill F
  If (Err.Number <> 10) Or (F(2) <> 5) Then Exit Function
  Main = 1
End Function
