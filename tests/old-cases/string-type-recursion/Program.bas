Type TS
  S As String
  Depth As Long
End Type

Function Build(ByVal N As Long) As TS
  Dim Below As TS
  If N = 0 Then Exit Function
  Below = Build(N - 1)
  Build.S = Below.S & ChrW$(48 + (N Mod 10))
  Build.Depth = Below.Depth + 1
End Function

Function Main() As Long
  Dim I As Long
  Dim R As TS
  For I = 1 To 100
    R = Build(1000)
  Next I
  If Len(R.S) = 1000 And R.Depth = 1000 And Left$(R.S, 3) = "123" Then Main = 1
End Function
