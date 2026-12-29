Option Explicit
Type Rec
  B As Byte
  C As Currency
End Type
Dim ModC As Currency
Function Twice(ByVal V As Currency) As Currency
  Twice = V * 2
End Function
Sub AddTo(ByRef V As Currency, ByVal D As Currency)
  V = V + D
End Sub
Function Whole(ByVal L As Long) As Long
  Whole = L
End Function
Sub Main()
  Console.Show
  Dim C As Currency, D As Currency, L As Long, I As Integer, F As Single, X As Double, B As Byte, K As Boolean
  Dim A(1 To 3) As Currency, DA() As Currency, R As Rec, N As Long
  C = 1.23456: Console.WriteLine "1.23456 " & C
  C = 1.23455: Console.WriteLine "1.23455 " & C
  C = 1.23465: Console.WriteLine "1.23465 " & C
  C = 0.00005: Console.WriteLine "0.00005 " & C
  C = 0.00015: Console.WriteLine "0.00015 " & C
  C = -0.00005: Console.WriteLine "-0.00005 " & C
  C = -1.23455: Console.WriteLine "-1.23455 " & C
  C = 922337203685477.5807@: Console.WriteLine "max " & C
  C = -922337203685477.5807@ - 0.0001@: Console.WriteLine "min " & C
  C = 922337203685477#: Console.WriteLine "922337203685477# " & C
  X = -922337203685477.5#: C = X: Console.WriteLine "-922337203685477.5# " & C
  X = 1E-300: C = X: Console.WriteLine "1E-300 " & C
  X = -0.00004999: C = X: Console.WriteLine "-0.00004999 " & C
  F = 1.23456: C = F: Console.WriteLine "single 1.23456 " & C
  Console.WriteLine "literals " & 1.5@ & " " & 100@ & " " & 1.23456@ & " " & 1E3@ & " " & 1.00005@ & " " & .5@ & " " & 5.@ & " " & 1D2@ & " " & 00001.50000@ & " " & 1.5E2@
  Console.WriteLine "literal halves " & 0.00005@ & " " & 0.00015@ & " " & -0.00025@ & " " & 0.000250001@ & " " & (-922337203685477@ - 0.5808@)
  C = 2.5: D = 0.1
  Console.WriteLine "C+D " & (C + D) & " C-D " & (C - D) & " C*D " & (C * D) & " C/D " & (C / D) & " C\2 " & (C \ 2) & " C Mod 2 " & (C Mod 2)
  Console.WriteLine "C+1 " & (C + 1) & " C+1& " & (C + 1&) & " C+1.5 " & (C + 1.5) & " C+1.5! " & (C + 1.5!) & " C+True " & (C + True) & " C*C " & (C * C) & " -C " & (-C) & " C^2 " & (C ^ 2)
  Console.WriteLine "C=2.5 " & (C = 2.5) & " C>D " & (C > D) & " " & C & "s"
  D = 0.0001: Console.WriteLine "D*D " & (D * D)
  D = 0.5: C = 0.0001: Console.WriteLine "0.0001*0.5 " & (C * D)
  C = 0.0003: Console.WriteLine "0.0003*0.5 " & (C * D)
  D = 1.0001: Console.WriteLine "1.0001*1.0001 " & (D * D)
  C = 10: D = 3: Console.WriteLine "10/3 " & (C / D)
  C = C / 3: Console.WriteLine "C=C/3 " & C
  C = 2.5: L = C: Console.WriteLine "L=2.5 " & L
  C = 3.5: L = C: Console.WriteLine "L=3.5 " & L
  C = -2.5: I = C: Console.WriteLine "I=-2.5 " & I
  C = 1.2345: F = C: X = C: Console.WriteLine "F,X=1.2345 " & F & " " & X
  C = 123456789012.3456@: X = C: F = C: Console.WriteLine "big " & X & " " & F
  C = 3: X = 0.33333: Console.WriteLine "3*0.33333# " & (C * X)
  F = 0.33333: Console.WriteLine "3*0.33333! " & (C * F)
  C = 1000: X = 0.00001: Console.WriteLine "1000*0.00001# " & (C * X) & " " & (C + X * 4 + X * 4)
  X = 0.00004: Console.WriteLine "C+X+X " & (C + X + X)
  C = 1: X = 0.00006: Console.WriteLine "1+0.00006 " & (C + X)
  X = 0.00005: Console.WriteLine "1+0.00005 " & (C + X)
  X = 0.00015: Console.WriteLine "1+0.00015 " & (C + X) & " 1-0.00015 " & (C - X)
  X = 1.00015: Console.WriteLine "1*1.00015 " & (C * X)
  C = 2: X = 0.00015: Console.WriteLine "2*0.00015 " & (C * X)
  C = 0: X = 0.00001: F = 0.00001
  Console.WriteLine "compare " & (C = X) & " " & (C < X) & " " & (C = F)
  C = 0.1: F = 0.1: X = 0.1: Console.WriteLine "0.1 " & (C = F) & " " & (C = X)
  C = 0.3: X = 0.1 + 0.2: Console.WriteLine "0.3 " & (C = X)
  C = 0.0001: If C Then Console.WriteLine "If 0.0001 True" Else Console.WriteLine "If 0.0001 False"
  C = 0: If C Then Console.WriteLine "If 0 True" Else Console.WriteLine "If 0 False"
  C = 0.0001: K = C: Console.WriteLine "K=0.0001 " & K
  K = True: C = K: Console.WriteLine "C=True " & C
  C = 7.5: D = 2: Console.WriteLine "7.5\2@ " & (C \ D) & " 7.5 Mod 2@ " & (C Mod D) & " 7.5\2 " & (C \ 2)
  C = 6.5: Console.WriteLine "6.5\1 " & (C \ 1)
  C = -7.5: Console.WriteLine "-7.5\2 " & (C \ 2)
  C = 1000000: D = 1000000: Console.WriteLine "1e6*1e6 " & (C * D)
  C = 30000000: D = 30000000: Console.WriteLine "3e7*3e7 " & (C * D)
  C = 5: Console.WriteLine "C And 3 " & (C And 3)
  C = 5.5: Console.WriteLine "Not 5.5 " & (Not C)
  C = 2.5: I = 3: B = 200: Console.WriteLine "C+I " & (C + I) & " C+B " & (C + B)
  C = 1.5: Console.WriteLine "C*1.5! " & (C * 1.5!)
  C = 0.0001: X = 0.5: Console.WriteLine "0.0001*0.5# " & (C * X)
  C = 0.0003: Console.WriteLine "0.0003*0.5# " & (C * X)
  C = 922337203685477.5807@: C = -C: Console.WriteLine "-max " & C
  C = 2.5: Console.WriteLine "index rounded " & Whole(C) & " " & A(C - 1)
  Console.WriteLine "len " & Len(C) & " " & Len(R)
  Console.WriteLine "Twice " & Twice(1.25) & " " & Twice(C) & " " & Twice(3)
  C = 1.5: AddTo C, 0.25: Console.WriteLine "AddTo " & C
  A(1) = 0.5: A(2) = A(1) * 3: A(3) = A(2) + 0.00004
  Console.WriteLine "array " & A(1) & " " & A(2) & " " & A(3)
  ReDim DA(0 To 2)
  DA(1) = 7.25: DA(2) = DA(1) - A(2)
  Console.WriteLine "dynamic " & DA(0) & " " & DA(1) & " " & DA(2)
  R.C = 2.75: R.B = R.C
  Console.WriteLine "member " & R.C & " " & R.B
  ModC = 0.125: Console.WriteLine "module " & ModC & " " & (ModC * 8)
  N = 0
  For C = 0 To 1 Step 0.1
    N = N + 1
  Next C
  Console.WriteLine "For " & N & " " & C
  N = 0
  For C = 1 To 3
    N = N + 1
  Next C
  Console.WriteLine "For no step " & N & " " & C
  N = 0
  For C = 1 To 0 Step -0.25
    N = N + 1
  Next
  Console.WriteLine "For down " & N & " " & C
  Select Case 2.5@
    Case 2.5
      Console.WriteLine "Select 2.5 matched"
    Case Else
      Console.WriteLine "Select 2.5 not matched"
  End Select
  C = 0.00004
  Select Case C
    Case 0
      Console.WriteLine "Select 0.00004 is 0"
    Case Else
      Console.WriteLine "Select 0.00004 is not 0"
  End Select
  X = 0.00004
  Select Case X
    Case 0@
      Console.WriteLine "Select Double 0.00004 is 0@"
    Case Else
      Console.WriteLine "Select Double 0.00004 is not 0@"
  End Select
End Sub
