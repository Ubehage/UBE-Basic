Option Explicit
Private Function Txt(ByVal K As Long) As String
  Txt = CStr(K) & "  "
End Function
Private Function Boom() As Long
  Err.Raise 5
End Function
Function Main() As Long
  Dim I As Long, V As Double, B As Boolean, Dt As Date, C As Currency, S As String, Cnt As Long, LL As LongLong
  Dt = #1/2/2000#
  On Error Resume Next
  For I = 1 To 300000
    S = String$(30, " ") & "1"
    V = Txt(I) + 1
    V = (S & "2") * 3
    V = Mid$(S, 2) - Txt(I)
    B = (Txt(I) & "x") > 3
    B = Txt(I) = True
    B = (S & "x") = True
    Dt = Txt(5) + Dt
    Dt = (S & "q") + Dt
    B = (S & "1") = Dt
    C = (S & "1") + C
    C = (S & "z") - C
    LL = (S & "1") \ 1
    LL = Not (S & "1")
    V = -(S & "x")
    V = Txt(I) + Boom()
    V = Boom() + Txt(I)
    V = (S & "1") * (S & "2")
    V = (S & "a") * (S & "2")
    Cnt = Cnt + 1
  Next I
  If ((Cnt = 300000) And (Err.Number = 13)) Then Main = 1
End Function
