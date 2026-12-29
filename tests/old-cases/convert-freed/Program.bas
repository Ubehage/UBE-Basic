Function Twice(ByVal N As Long) As Long
  On Error Resume Next
  Twice = N * 2
End Function

Function Show(ByVal S As String) As Long
  On Error Resume Next
  Show = Len(S)
End Function

Function Main() As Long
  On Error Resume Next
  Dim S As String
  Dim L As Long
  Dim I As Long
  Dim T As LongLong
  For I = 1 To 1000000
    S = I
    L = S & "0"
    T = T + Twice(S & "1") + Show(I)
    S = "x" & I
    L = S
  Next I
  If L = 10000000 And T > 0 And S = "x1000000" Then Main = 1
End Function
