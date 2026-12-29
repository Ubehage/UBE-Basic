Option Explicit
Private Function Txt(ByVal K As Long) As String
  Txt = CStr(K) & "  "
End Function
Function Main() As Long
  Dim I As Long, L As Long, S As String, D As Double, Cnt As Long, Z As Long
  On Error Resume Next
  For I = 1 To 300000
    L = 5
    Select Case L
      Case Txt(1), Txt(2) & "x", Txt(3) To Txt(4), Is < Txt(0)
      Case Txt(5): Cnt = Cnt + 1
    End Select
    D = 2.5
    Select Case D
      Case Txt(1) To (Txt(2) & "q")
      Case Txt(2) & ".5"
    End Select
    S = Txt(7)
    Select Case S
      Case 1 To I, 2.5, 1 \ Z, True
      Case Else
    End Select
  Next I
  If ((Cnt = 300000) And (Err.Number = 11)) Then Main = 1
End Function
