Dim Count As Long
Sub S()
  Err.Raise 9
  Count = Count - 1
End Sub
Function Main() As Long
  On Error Resume Next
  Dim I As Long
  For I = 1 To 1000000
    S
    If Err.Number = 9 Then Count = Count + 1
  Next I
  If Count = 1000000 Then Main = 42
End Function
