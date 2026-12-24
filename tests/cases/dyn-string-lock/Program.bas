Dim S() As String
Dim E As Long

Sub Change(T As String)
  On Error Resume Next
  ReDim S(5)
  E = Err
  T = "new"
End Sub

Function Main() As Long
  On Error Resume Next
  ReDim S(1 To 2)
  S(1) = "old"
  Change S(1)
  Main = (E * 100) + (UBound(S) * 10) + Len(S(1))
End Function