' Select Case with Variants (0.0.100), as VB6 (measured 2026-12-11): a Variant's Select Case compares each
' Case as = < > would (typed-side rules, VariantCompare); Null matches no Case. A typed Select Case reads a
' Variant Case as its own type (Long 2 matches 2.4). An error in a Case counts as no match (UBE; VB6 goes into
' that Case), so Case Null with a typed Select Case is no match, with error 94. The value is worked out once.
Option Explicit
Private Calls As Long

Private Function SelA(V As Variant) As String
  On Error Resume Next
  SelA = "else"
  Select Case V
    Case 10: SelA = "10"
    Case 9 To 11: SelA = "9 To 11"
    Case "10": SelA = """10"""
    Case Is > 100: SelA = "Is > 100"
    Case "9" To "11": SelA = """9"" To ""11"""
  End Select
  SelA = SelA & " err=" & Err.Number
End Function

Private Function SelB(V As Variant) As String
  On Error Resume Next
  SelB = "else"
  Select Case V
    Case 5.4: SelB = "5.4"
    Case "5": SelB = """5"""
    Case 5: SelB = "5"
    Case Is < "6": SelB = "Is < ""6"""
  End Select
  SelB = SelB & " err=" & Err.Number
End Function

Private Function SelC(V As Variant) As String
  On Error Resume Next
  SelC = "else"
  Select Case V
    Case Null: SelC = "Null"
    Case 0: SelC = "0"
    Case "": SelC = """"""
    Case Is < 10: SelC = "Is < 10"
    Case Is > 10: SelC = "Is > 10"
    Case 2 To 3: SelC = "2 To 3"
  End Select
  SelC = SelC & " err=" & Err.Number
End Function

Private Function SelD(ByVal L As Long, V As Variant) As String
  On Error Resume Next
  SelD = "else"
  Select Case L
    Case V: SelD = "V"
    Case Is < V: SelD = "Is < V"
    Case Is > V: SelD = "Is > V"
  End Select
  SelD = SelD & " err=" & Err.Number
End Function

Private Function SelE(ByVal S As String, V As Variant) As String
  On Error Resume Next
  SelE = "else"
  Select Case S
    Case V: SelE = "V"
    Case Is < V: SelE = "Is < V"
    Case Is > V: SelE = "Is > V"
  End Select
  SelE = SelE & " err=" & Err.Number
End Function

Private Function SelF(W As Variant, V As Variant) As String
  On Error Resume Next
  SelF = "else"
  Select Case W
    Case V: SelF = "V"
    Case Is < V: SelF = "Is < V"
    Case Is > V: SelF = "Is > V"
  End Select
  SelF = SelF & " err=" & Err.Number
End Function

Private Function SelG(ByVal D As Double, V As Variant) As String
  On Error Resume Next
  SelG = "else"
  Select Case D
    Case V: SelG = "V"
    Case Is < V: SelG = "Is < V"
    Case Is > V: SelG = "Is > V"
  End Select
  SelG = SelG & " err=" & Err.Number
End Function

Private Function Counted() As Variant
  Calls = Calls + 1
  Counted = 7
End Function

Private Function SelH(V As Variant, Lo As Variant, Hi As Variant) As String
  On Error Resume Next
  SelH = "else"
  Select Case V
    Case Lo To Hi: SelH = "Lo To Hi"
  End Select
  SelH = SelH & " err=" & Err.Number
End Function

Private Function SelK(V As Variant) As String
  On Error Resume Next
  On Error Resume Next
  SelK = "else"
  Select Case V
    Case CLng("x"): SelK = "bad item"
    Case 1: SelK = "1"
  End Select
  SelK = SelK & " err=" & Err.Number
End Function

Sub Main()
  On Error Resume Next
  Console.Show
  Dim V As Variant, W As Variant, X As Variant, Y As Variant
  Dim I As Integer, L As Long, D As Double, S As Single, C As Currency
  Console.WriteLine "== A: Case 10 / 9 To 11 / ""10"" / Is > 100 / ""9"" To ""11"" =="
  V = "10": Console.WriteLine "Str 10: " & SelA(V)
  V = "abc": Console.WriteLine "Str abc: " & SelA(V)
  I = 10: V = I: Console.WriteLine "Int 10: " & SelA(V)
  V = 10.4: Console.WriteLine "Dbl 10.4: " & SelA(V)
  V = "95": Console.WriteLine "Str 95: " & SelA(V)
  V = True: Console.WriteLine "True: " & SelA(V)
  V = "1000": Console.WriteLine "Str 1000: " & SelA(V)
  Console.WriteLine "== B: Case 5.4 / ""5"" / 5 / Is < ""6"" =="
  L = 5: V = L: Console.WriteLine "Lng 5: " & SelB(V)
  V = "5": Console.WriteLine "Str 5: " & SelB(V)
  V = 5.4: Console.WriteLine "Dbl 5.4: " & SelB(V)
  S = 5.4: V = S: Console.WriteLine "Sng 5.4: " & SelB(V)
  C = 5.4: V = C: Console.WriteLine "Cur 5.4: " & SelB(V)
  V = 3: Console.WriteLine "Int 3: " & SelB(V)
  V = "55": Console.WriteLine "Str 55: " & SelB(V)
  V = "4": Console.WriteLine "Str 4: " & SelB(V)
  Console.WriteLine "== C: Case Null / 0 / """" / Is < 10 / Is > 10 / 2 To 3 =="
  V = Null: Console.WriteLine "Null: " & SelC(V)
  V = Empty: Console.WriteLine "Empty: " & SelC(V)
  V = "": Console.WriteLine "Str empty: " & SelC(V)
  V = 2.5: Console.WriteLine "Dbl 2.5: " & SelC(V)
  V = "x": Console.WriteLine "Str x: " & SelC(V)
  V = #1/1/2001#: Console.WriteLine "Date: " & SelC(V)
  Console.WriteLine "== D: Long L / Case V, Is < V, Is > V =="
  V = 2.4: Console.WriteLine "L 2, Dbl 2.4: " & SelD(2, V)
  V = 2.6: Console.WriteLine "L 2, Dbl 2.6: " & SelD(2, V)
  V = "10": Console.WriteLine "L 10, Str 10: " & SelD(10, V)
  V = "9": Console.WriteLine "L 10, Str 9: " & SelD(10, V)
  V = "abc": Console.WriteLine "L 10, Str abc: " & SelD(10, V)
  V = Null: Console.WriteLine "L 3, Null: " & SelD(3, V)
  V = Empty: Console.WriteLine "L 0, Empty: " & SelD(0, V)
  V = "": Console.WriteLine "L 0, Str empty: " & SelD(0, V)
  Console.WriteLine "== E: String S / Case V =="
  I = 10: V = I: Console.WriteLine "S 10, Int 10: " & SelE("10", V)
  I = 9: V = I: Console.WriteLine "S 10, Int 9: " & SelE("10", V)
  Console.WriteLine "S abc, Int 9: " & SelE("abc", V)
  V = "9": Console.WriteLine "S 10, Str 9: " & SelE("10", V)
  V = Null: Console.WriteLine "S x, Null: " & SelE("x", V)
  V = Empty: Console.WriteLine "S empty, Empty: " & SelE("", V)
  Console.WriteLine "== F: Variant W / Case Variant V =="
  I = 10: W = "10": V = I: Console.WriteLine "Str 10, Int 10: " & SelF(W, V)
  I = 9: W = "10": V = I: Console.WriteLine "Str 10, Int 9: " & SelF(W, V)
  I = 10: W = I: V = "99": Console.WriteLine "Int 10, Str 99: " & SelF(W, V)
  D = 10: W = I: V = D: Console.WriteLine "Int 10, Dbl 10: " & SelF(W, V)
  W = Null: V = Null: Console.WriteLine "Null, Null: " & SelF(W, V)
  W = Empty: V = "": Console.WriteLine "Empty, Str empty: " & SelF(W, V)
  Console.WriteLine "== G: Double D / Case V =="
  L = 2: V = L: Console.WriteLine "D 2.4, Lng 2: " & SelG(2.4, V)
  Console.WriteLine "== H: Variant ranges =="
  X = 1: Y = 9
  V = 5: Console.WriteLine "5 in 1 To 9: " & SelH(V, X, Y)
  W = Null: Console.WriteLine "5 in 1 To Null: " & SelH(V, X, W)
  Console.WriteLine "5 in Null To 9: " & SelH(V, W, Y)
  V = "5": Console.WriteLine "Str 5 in 1 To 9: " & SelH(V, X, Y)
  X = "1": Y = "9": Console.WriteLine "Str 5 in Str 1 To Str 9: " & SelH(V, X, Y)
  X = "10": Console.WriteLine "Str 5 in Str 10 To Str 9: " & SelH(V, X, Y)
  V = 5: X = 9: Y = 1: Console.WriteLine "5 in 9 To 1: " & SelH(V, X, Y)
  Console.WriteLine "== K: error in an item =="
  V = 1: Console.WriteLine "1: " & SelK(V)
  Console.WriteLine "== once =="
  Calls = 0
  Select Case Counted()
    Case 1, 2, 3: Console.WriteLine "small"
    Case 7: Console.WriteLine "seven"
  End Select
  Console.WriteLine "calls=" & Calls
  Select Case V + 1
    Case 2: Console.WriteLine "V + 1 is 2"
  End Select
  Console.WriteLine "== Singles =="
  S = 5.4: D = 5.4: C = 5.4
  V = S: W = D
  Console.WriteLine "VS = VD: " & (V = W) & " VS < VD: " & (V < W) & " VS > VD: " & (V > W)
  Console.WriteLine "VS = 5.4: " & (V = 5.4) & " VS < 5.4: " & (V < 5.4)
  Console.WriteLine "VS = D: " & (V = D) & " VS < D: " & (V < D)
  Console.WriteLine "VD = S: " & (W = S) & " VD > S: " & (W > S)
  W = C
  Console.WriteLine "VS = VC: " & (V = W) & " VS < VC: " & (V < W)
  S = 0.1: V = S: W = 0.1
  Console.WriteLine "VS0.1 = VD0.1: " & (V = W) & " < " & (V < W) & " > " & (V > W)
  S = 16777217: D = 16777217: V = S: W = D
  Console.WriteLine "VS 16777217 = VD: " & (V = W) & " < " & (V < W)
  S = 3.4E+38: V = S: W = 1E+300
  Console.WriteLine "VS max < VD 1E300: " & (V < W) & " = " & (V = W)
  S = 5.4: L = 5: V = S: W = L
  Console.WriteLine "VS5.4 > VL5: " & (V > W)
  Console.WriteLine "== end =="
End Sub
