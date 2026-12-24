Option Explicit
Function Bits(ByVal D As Double) As String
  On Error Resume Next
  Dim H As Long, L As Long
  L = PeekLong(VarPtr(D))
  H = PeekLong(VarPtr(D) + 4)
  Bits = Right$("0000000" & Hex$(H), 8) & Right$("0000000" & Hex$(L), 8)
End Function
Sub One(ByVal Which As Long, ByVal X As Double, ByVal Y As Double)
  On Error Resume Next
  Dim R As Double, N As Long
  Err.Clear
  R = -77
  Select Case Which
    Case 1
      R = Sqr(X)
    Case 2
      R = Exp(X)
    Case 3
      R = Log(X)
    Case 4
      R = Sin(X)
    Case 5
      R = Cos(X)
    Case 6
      R = Tan(X)
    Case 7
      R = Atn(X)
    Case 8
      R = X ^ Y
  End Select
  N = Err.Number
  If N <> 0 Then
    Console.WriteLine Which & " " & Bits(X) & Bits(Y) & "err " & N
  Else
    Console.WriteLine Which & " " & Bits(X) & Bits(Y) & Bits(R)
  End If
End Sub
Sub Main()
  On Error Resume Next
  Console.Show
  Dim W As Long, I As Long, K As Long, J As Long, X As Double, Y As Double
  For W = 1 To 7
    For I = -3000 To 3000 Step 37
      X = I / 128
      One W, X, 0
    Next I
    For K = -60 To 70 Step 7
      For I = 0 To 15 Step 5
        X = (16 + I) / 16
        If K >= 0 Then
          For J = 1 To K
            X = X * 2
          Next J
        Else
          For J = 1 To -K
            X = X / 2
          Next J
        End If
        One W, X, 0
        One W, -X, 0
      Next I
    Next K
  Next W
  For I = -40 To 40 Step 3
    For K = -24 To 24 Step 2
      X = I / 8
      Y = K / 4
      One 8, X, Y
    Next K
  Next I
End Sub
