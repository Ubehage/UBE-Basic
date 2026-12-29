Attribute VB_Name = "NearHalf"
Option Explicit
' (the types and helpers that this test needs to see the bits of a Double)
Private Type Halves
  L As Long
  H As Long
End Type
Private Type Whole
  D As Double
End Type
Dim Same As Long
Const P1 = 1.0000000000000002# ^ 0.5#
Const P2 = 1.0000000000000004# ^ 0.25#
Const P3 = 0.99999999999999978# ^ (-0.5#)
Const P4 = 1.0000000000000007# ^ 0.5#
Const P5 = 1.0000000000000013# ^ 0.25#
Const P6 = 0.99999999999999933# ^ (-0.5#)
Const P7 = 1.0000000000000011# ^ 0.5#
Const P8 = 1.0000000000000022# ^ 0.25#
Const P9 = 0.99999999999999889# ^ (-0.5#)
Const P10 = 1.0000000000000016# ^ 0.5#
Const P11 = 1.0000000000000031# ^ 0.25#
Const P12 = 0.99999999999999845# ^ (-0.5#)
Const P13 = 1.0000000000000224# ^ 0.5#
Const P14 = 1.0000000000000449# ^ 0.25#
Const P15 = 0.99999999999997757# ^ (-0.5#)
Const P16 = 1.0000000000000566# ^ 0.5#
Const P17 = 1.0000000000001132# ^ 0.25#
Const P18 = 0.99999999999994338# ^ (-0.5#)
Const P19 = 4.1495155688809939E+180# ^ 0.5#
Const P20 = 4.1495155688809925E+180# ^ 0.5#
Const P21 = 4.149515568880992E+180# ^ (-0.5#)
Const P22 = 4.1495155688809957E+180# ^ 0.5#
Const P23 = 4.1495155688809916E+180# ^ 0.5#
Const P24 = 4.1495155688809902E+180# ^ (-0.5#)
Const P25 = 2.4099198651028847E-181# ^ 0.5#
Const P26 = 2.4099198651028839E-181# ^ 0.5#
Const P27 = 2.4099198651028836E-181# ^ (-0.5#)
Const P28 = 2.4099198651028857E-181# ^ 0.5#
Const P29 = 2.4099198651028833E-181# ^ 0.5#
Const P30 = 2.4099198651028825E-181# ^ (-0.5#)
Const P31 = 4.4942328371557908E+307# ^ 0.5#
Const P32 = 4.4942328371557893E+307# ^ 0.5#
Const P33 = 4.4942328371557888E+307# ^ (-0.5#)
Const P34 = 4.4942328371557928E+307# ^ 0.5#
Const P35 = 4.4942328371557883E+307# ^ 0.5#
Const P36 = 4.4942328371557868E+307# ^ (-0.5#)
Const P37 = 4.9406564584124654E-324# ^ 0.5#
Const P38 = 4.9406564584124654E-324# ^ 0.5#
Const P39 = 4.9406564584124654E-324# ^ (-0.5#)
Const P40 = 4.9406564584124654E-324# ^ 0.5#
Const P41 = 4.9406564584124654E-324# ^ 0.5#
Const P42 = 4.9406564584124654E-324# ^ (-0.5#)
'Returns the 16 hex digits of a Double's bits.
Function Bits(ByVal D As Double) As String
  Dim H As Long, L As Long
  L = HalfOf(D, False)
  H = HalfOf(D, True)
  Bits = HexOf(H) & HexOf(L)
End Function
'Returns the Double with these bits.
Function FromBits(ByVal High As Long, ByVal Low As Long) As Double
  Dim P As Halves, Q As Whole
  P.L = Low
  P.H = High
  LSet Q = P
  FromBits = Q.D
End Function
'Prints Exp (2), Log (3) or ^ (8) of X (and Y) as the bits of X, Y and the result, or the error.
Sub One(ByVal Which As Long, ByVal XHigh As Long, ByVal XLow As Long, ByVal YHigh As Long, ByVal YLow As Long)
  Dim X As Double, Y As Double, R As Double, N As Long
  X = FromBits(XHigh, XLow)
  Y = FromBits(YHigh, YLow)
  Err.Clear
  R = -77
  Select Case Which
    Case 2
      R = Exp(X)
    Case 3
      R = Log(X)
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
'The run-time values, then the constants compared with them.
Sub Main(): Console.Show
  One 2, &H3C9FFFFF&, &HFFFFFFFA&, &H00000000&, &H00000000&
  One 2, &HBC8FFFFF&, &HFFFFFFFA&, &H00000000&, &H00000000&
  One 2, &H3C9FFFFF&, &HFFFFFFFC&, &H00000000&, &H00000000&
  One 2, &HBC8FFFFF&, &HFFFFFFFC&, &H00000000&, &H00000000&
  One 2, &H3C9FFFFF&, &HFFFFFFFE&, &H00000000&, &H00000000&
  One 2, &HBC8FFFFF&, &HFFFFFFFE&, &H00000000&, &H00000000&
  One 2, &H3CA00000&, &H00000000&, &H00000000&, &H00000000&
  One 2, &HBC900000&, &H00000000&, &H00000000&, &H00000000&
  One 2, &H3CA00000&, &H00000001&, &H00000000&, &H00000000&
  One 2, &HBC900000&, &H00000001&, &H00000000&, &H00000000&
  One 2, &H3CA00000&, &H00000002&, &H00000000&, &H00000000&
  One 2, &HBC900000&, &H00000002&, &H00000000&, &H00000000&
  One 2, &H3CA00000&, &H00000003&, &H00000000&, &H00000000&
  One 2, &HBC900000&, &H00000003&, &H00000000&, &H00000000&
  One 3, &H6A562A88&, &H613629B6&, &H00000000&, &H00000000&
  One 8, &H3FF00000&, &H00000001&, &H3FE00000&, &H00000000&
  One 8, &H3FF00000&, &H00000002&, &H3FD00000&, &H00000000&
  One 8, &H3FEFFFFF&, &HFFFFFFFE&, &HBFE00000&, &H00000000&
  One 8, &H3FF00000&, &H00000003&, &H3FE00000&, &H00000000&
  One 8, &H3FF00000&, &H00000006&, &H3FD00000&, &H00000000&
  One 8, &H3FEFFFFF&, &HFFFFFFFA&, &HBFE00000&, &H00000000&
  One 8, &H3FF00000&, &H00000005&, &H3FE00000&, &H00000000&
  One 8, &H3FF00000&, &H0000000A&, &H3FD00000&, &H00000000&
  One 8, &H3FEFFFFF&, &HFFFFFFF6&, &HBFE00000&, &H00000000&
  One 8, &H3FF00000&, &H00000007&, &H3FE00000&, &H00000000&
  One 8, &H3FF00000&, &H0000000E&, &H3FD00000&, &H00000000&
  One 8, &H3FEFFFFF&, &HFFFFFFF2&, &HBFE00000&, &H00000000&
  One 8, &H3FF00000&, &H00000065&, &H3FE00000&, &H00000000&
  One 8, &H3FF00000&, &H000000CA&, &H3FD00000&, &H00000000&
  One 8, &H3FEFFFFF&, &HFFFFFF36&, &HBFE00000&, &H00000000&
  One 8, &H3FF00000&, &H000000FF&, &H3FE00000&, &H00000000&
  One 8, &H3FF00000&, &H000001FE&, &H3FD00000&, &H00000000&
  One 8, &H3FEFFFFF&, &HFFFFFE02&, &HBFE00000&, &H00000000&
  One 8, &H65700000&, &H00000001&, &H3FE00000&, &H00000000&
  One 8, &H656FFFFF&, &HFFFFFFFF&, &H3FE00000&, &H00000000&
  One 8, &H656FFFFF&, &HFFFFFFFE&, &HBFE00000&, &H00000000&
  One 8, &H65700000&, &H00000003&, &H3FE00000&, &H00000000&
  One 8, &H656FFFFF&, &HFFFFFFFD&, &H3FE00000&, &H00000000&
  One 8, &H656FFFFF&, &HFFFFFFFA&, &HBFE00000&, &H00000000&
  One 8, &H1A700000&, &H00000001&, &H3FE00000&, &H00000000&
  One 8, &H1A6FFFFF&, &HFFFFFFFF&, &H3FE00000&, &H00000000&
  One 8, &H1A6FFFFF&, &HFFFFFFFE&, &HBFE00000&, &H00000000&
  One 8, &H1A700000&, &H00000003&, &H3FE00000&, &H00000000&
  One 8, &H1A6FFFFF&, &HFFFFFFFD&, &H3FE00000&, &H00000000&
  One 8, &H1A6FFFFF&, &HFFFFFFFA&, &HBFE00000&, &H00000000&
  One 8, &H7FD00000&, &H00000001&, &H3FE00000&, &H00000000&
  One 8, &H7FCFFFFF&, &HFFFFFFFF&, &H3FE00000&, &H00000000&
  One 8, &H7FCFFFFF&, &HFFFFFFFE&, &HBFE00000&, &H00000000&
  One 8, &H7FD00000&, &H00000003&, &H3FE00000&, &H00000000&
  One 8, &H7FCFFFFF&, &HFFFFFFFD&, &H3FE00000&, &H00000000&
  One 8, &H7FCFFFFF&, &HFFFFFFFA&, &HBFE00000&, &H00000000&
  One 8, &H00000000&, &H00000001&, &H3FE00000&, &H00000000&
  One 8, &H00000000&, &H00000001&, &H3FE00000&, &H00000000&
  One 8, &H00000000&, &H00000001&, &HBFE00000&, &H00000000&
  One 8, &H00000000&, &H00000001&, &H3FE00000&, &H00000000&
  One 8, &H00000000&, &H00000001&, &H3FE00000&, &H00000000&
  One 8, &H00000000&, &H00000001&, &HBFE00000&, &H00000000&
  If Bits(P1) = Bits(FromBits(&H3FF00000&, &H00000001&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P2) = Bits(FromBits(&H3FF00000&, &H00000002&) ^ FromBits(&H3FD00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P3) = Bits(FromBits(&H3FEFFFFF&, &HFFFFFFFE&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P4) = Bits(FromBits(&H3FF00000&, &H00000003&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P5) = Bits(FromBits(&H3FF00000&, &H00000006&) ^ FromBits(&H3FD00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P6) = Bits(FromBits(&H3FEFFFFF&, &HFFFFFFFA&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P7) = Bits(FromBits(&H3FF00000&, &H00000005&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P8) = Bits(FromBits(&H3FF00000&, &H0000000A&) ^ FromBits(&H3FD00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P9) = Bits(FromBits(&H3FEFFFFF&, &HFFFFFFF6&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P10) = Bits(FromBits(&H3FF00000&, &H00000007&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P11) = Bits(FromBits(&H3FF00000&, &H0000000E&) ^ FromBits(&H3FD00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P12) = Bits(FromBits(&H3FEFFFFF&, &HFFFFFFF2&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P13) = Bits(FromBits(&H3FF00000&, &H00000065&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P14) = Bits(FromBits(&H3FF00000&, &H000000CA&) ^ FromBits(&H3FD00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P15) = Bits(FromBits(&H3FEFFFFF&, &HFFFFFF36&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P16) = Bits(FromBits(&H3FF00000&, &H000000FF&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P17) = Bits(FromBits(&H3FF00000&, &H000001FE&) ^ FromBits(&H3FD00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P18) = Bits(FromBits(&H3FEFFFFF&, &HFFFFFE02&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P19) = Bits(FromBits(&H65700000&, &H00000001&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P20) = Bits(FromBits(&H656FFFFF&, &HFFFFFFFF&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P21) = Bits(FromBits(&H656FFFFF&, &HFFFFFFFE&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P22) = Bits(FromBits(&H65700000&, &H00000003&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P23) = Bits(FromBits(&H656FFFFF&, &HFFFFFFFD&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P24) = Bits(FromBits(&H656FFFFF&, &HFFFFFFFA&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P25) = Bits(FromBits(&H1A700000&, &H00000001&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P26) = Bits(FromBits(&H1A6FFFFF&, &HFFFFFFFF&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P27) = Bits(FromBits(&H1A6FFFFF&, &HFFFFFFFE&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P28) = Bits(FromBits(&H1A700000&, &H00000003&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P29) = Bits(FromBits(&H1A6FFFFF&, &HFFFFFFFD&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P30) = Bits(FromBits(&H1A6FFFFF&, &HFFFFFFFA&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P31) = Bits(FromBits(&H7FD00000&, &H00000001&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P32) = Bits(FromBits(&H7FCFFFFF&, &HFFFFFFFF&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P33) = Bits(FromBits(&H7FCFFFFF&, &HFFFFFFFE&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P34) = Bits(FromBits(&H7FD00000&, &H00000003&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P35) = Bits(FromBits(&H7FCFFFFF&, &HFFFFFFFD&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P36) = Bits(FromBits(&H7FCFFFFF&, &HFFFFFFFA&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P37) = Bits(FromBits(&H00000000&, &H00000001&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P38) = Bits(FromBits(&H00000000&, &H00000001&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P39) = Bits(FromBits(&H00000000&, &H00000001&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P40) = Bits(FromBits(&H00000000&, &H00000001&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P41) = Bits(FromBits(&H00000000&, &H00000001&) ^ FromBits(&H3FE00000&, &H00000000&)) Then Same = Same + 1
  If Bits(P42) = Bits(FromBits(&H00000000&, &H00000001&) ^ FromBits(&HBFE00000&, &H00000000&)) Then Same = Same + 1
  Console.WriteLine Same & " of 42 constants the same"
End Sub
Function HalfOf(ByVal D As Double, ByVal High As Boolean) As Long
  Dim P As Halves, Q As Whole
  Q.D = D
  LSet P = Q
  If High Then HalfOf = P.H Else HalfOf = P.L
End Function
Function HexOf(ByVal V As Long) As String
  Dim I As Long, N As Long
  For I = 1 To 8
    N = V And 15
    HexOf = Mid$("0123456789ABCDEF", N + 1, 1) & HexOf
    V = (V And &HFFFFFFF0) \ 16 And &HFFFFFFF
  Next
End Function
