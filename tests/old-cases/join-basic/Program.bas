Function Main() As Long
  Dim A(0 To 2) As String
  Dim E(1 To 2) As String
  Dim D() As String
  Dim S As String
  A(0) = "a": A(1) = "": A(2) = "c"
  If (Join(A, ",") <> "a,,c") Or (Join(A) <> "a  c") Or (Join(A, "") <> "ac") Or (Len(Join(A, "--")) <> 6) Then Exit Function
  E(1) = "x": E(2) = "y"
  If (Join(E, "--") <> "x--y") Then Exit Function
  ReDim D(5 To 5)
  D(5) = "one"
  If (Join(D, ",") <> "one") Then Exit Function
  ReDim D(1 To 3)
  If (Join(D, ",") <> ",,") Or (Join(D, "") <> "") Then Exit Function
  D(2) = ChrW$(8364)
  S = "<" & Join(D, ChrW$(955)) & ">"
  If (S <> "<" & ChrW$(955) & ChrW$(8364) & ChrW$(955) & ">") Then Exit Function
  If (Err.Number = 0) Then Main = 1
End Function
