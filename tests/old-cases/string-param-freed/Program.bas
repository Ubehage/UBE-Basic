Sub ByValue(ByVal A As String)
  A = A & "y"
End Sub

Sub ByReference(A As String)
  If Len(A) <> 1000 Then A = ""
End Sub

Function Make(ByVal N As Long) As String
  Make = String$(N, "z")
End Function

Function Main() As Long
  Dim S As String
  Dim L As LongLong
  Dim I As Long
  S = String$(1000, "x")
  For I = 1 To 2000000
    ByValue S
    ByValue S & "a"
    ByReference (S)
    ByReference S & ""
    ByReference Make(1000)
    L = L + Len(Make(1000))
    Make 1000
    Call Make(1000)
    ByValue Make(1000)
  Next I
  If L = 2000000000 And Len(S) = 1000 Then Main = 1
End Function
