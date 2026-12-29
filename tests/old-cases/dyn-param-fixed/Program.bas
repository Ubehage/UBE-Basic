Dim K(1 To 4) As Long
Dim E As Long

Sub Touch(A() As Long)
  On Error Resume Next
  A(2) = 222
End Sub

Sub Limits(A() As Long, L As Long, U As Long)
  On Error Resume Next
  L = LBound(A)
  U = UBound(A)
End Sub

Sub Grow(A() As Long)
  On Error Resume Next
  ReDim A(1 To 9)
  E = Err
End Sub

Sub Clear(A() As Long)
  On Error Resume Next
  Erase A
End Sub

Function Middle(A() As Long) As Long
  On Error Resume Next
  Middle = (UBound(A, 2) * 100) + A(1, 2)
End Function

Function Main() As Long
  On Error Resume Next
  Dim T(1 To 2, 1 To 3) As Long
  Dim Big(0 To 99999) As Long
  Dim L As Long
  Dim U As Long
  Dim R As Long
  K(3) = 3
  Touch K
  Limits K, L, U
  R = (K(2) * 100) + (L * 10) + U
  Grow K
  R = (R * 100) + E
  R = (R * 10) + UBound(K)
  Clear K
  R = (R * 10) + K(3) + K(2)
  T(1, 2) = 12
  If (Middle(T) <> 312) Then
    Main = 1
    Exit Function
  End If
  Big(99999) = 5
  Touch Big
  If ((Big(2) <> 222) Or (Big(99999) <> 5)) Then
    Main = 2
    Exit Function
  End If
  Main = R
End Function