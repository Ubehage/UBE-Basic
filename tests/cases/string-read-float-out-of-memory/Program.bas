Option Explicit
Private Parts(0 To 99999) As String
Private Count As Long
Private Sub FillMemory()
  On Error Resume Next
  Dim Size As Long
  Size = 1048576
  Do While ((Size > 0) And (Count < 99999))
    Parts(Count) = String$(Size, "a")
    If (Err.Number = 0) Then
      Count = (Count + 1)
    Else
      Err.Clear
      Size = (Size \ 2)
    End If
  Loop
End Sub
Function Main() As Long
  Dim D As Double, I As Long, Bad As Long, B As Boolean
  Dim E(1 To 6) As Long
  Dim T1 As String, T2 As String
  T1 = "&H7FFFFFFFFFFFFFFF"
  T2 = "123456789012345678901234567890"
  FillMemory
  FillMemory
  On Error Resume Next
  D = 2.5
  Err.Clear: D = CDbl(T1): E(1) = Err.Number
  Err.Clear: D = Val(T1): E(2) = Err.Number
  Err.Clear: B = IsNumeric(T1): E(3) = Err.Number
  Err.Clear: D = CDbl(T2): E(4) = Err.Number
  Err.Clear: D = Val(T2): E(5) = Err.Number
  Err.Clear: B = IsNumeric(T2): E(6) = Err.Number
  For I = 1 To 6
    If (E(I) <> 7) Then Bad = Bad + (2 ^ (I - 1))
  Next
  If (D <> 2.5) Then Bad = Bad + 64
  Main = Bad
End Function
