Option Explicit
Private Function Txt(ByVal K As Long) As String
  Txt = CStr(K) & "  "
End Function
Private Function Boom() As Long
  Err.Raise 5
End Function
Function Main() As Long
  Dim I As Long, J As Long, N As Long, S As String, Cnt As Long, A(3) As Long, R() As Long, V As Variant, D As Double, Dt As Date, X As String
  V = Array(1, 2, 3)
  On Error Resume Next
  For I = 1 To 300000
    S = String$(30, " ") & "1"
    If Txt(I) Then N = N + 1
    If (S & "x") Then N = N - 1
    J = 2
    Do While Txt(J)
      J = J - 1
    Loop
    N = A(Txt(1)) + A(Mid$(S, 2)) + V(Txt(2)) + A(S & "x")
    A(Txt(2)) = Boom()
    A(S & "1") = 5
    N = UBound(A, Txt(1))
    ReDim R(Txt(3))
    ReDim R(S & "q")
    For J = Txt(1) To Mid$(S, 3) Step (S & "")
    Next J
    For D = Txt(1) To (S & "x")
    Next D
    For Dt = Txt(1) To Txt(2)
    Next Dt
    X = "abc": Mid$(X, Txt(1)) = "z"
    Err.Number = Txt(5)
    Err.Raise (S & "z")
    Cnt = Cnt + 1
  Next I
  If ((Cnt = 300000) And (Err.Number = 13)) Then Main = 1
End Function
