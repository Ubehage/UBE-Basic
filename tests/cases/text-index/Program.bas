Option Explicit

Private Function Txt(ByVal T As String) As String
  Txt = T
End Function

Sub Main()
  Console.Show
  Dim A(5) As Long, M(3, 3) As Long, V As Variant, W(2) As Variant, R() As String, I As Long, S As String
  For I = 0 To 5: A(I) = I * 10: Next I
  For I = 0 To 3: M(I, 2) = I: M(1, I) = 10 + I: Next I
  Console.WriteLine A("2") & " " & A(" 3 ") & " " & A("2.5") & " " & A("3.5") & " " & A("&H4") & " " & A(Txt("1"))
  A("3") = 33: Console.WriteLine "A(3) " & A(3)
  S = "4": A(S) = A(S) + 1: Console.WriteLine "A(4) " & A(4)
  Console.WriteLine "M " & M("1", "2") & " " & M(2, "2") & " " & M("1", 3)
  Console.WriteLine "bounds " & LBound(M, "2") & " " & UBound(M, "1") & " " & UBound(A, " 1 ")
  V = Array(10, 11, 12)
  Console.WriteLine "V " & V("1") & " " & V(Txt("2"))
  V("0") = 99: Console.WriteLine "V(0) " & V(0)
  W("1") = "w": Console.WriteLine "W(1) " & W(1)
  ReDim R(2): R("2") = "r": Console.WriteLine "R(2) " & R(2)
  On Error Resume Next
  I = 7: I = A("abc"): Console.WriteLine "abc " & I & " error " & Err.Number: Err.Clear
  I = 7: I = A(""): Console.WriteLine "empty " & I & " error " & Err.Number: Err.Clear
  I = 7: I = A("9"): Console.WriteLine "9 " & I & " error " & Err.Number: Err.Clear
  I = 7: I = A("1e30"): Console.WriteLine "1e30 " & I & " error " & Err.Number: Err.Clear
  A("abc") = 5: Console.WriteLine "store abc error " & Err.Number: Err.Clear
  I = 7: I = UBound(M, "abc"): Console.WriteLine "UBound abc " & I & " error " & Err.Number: Err.Clear
  I = 7: I = V("x"): Console.WriteLine "V(x) " & I & " error " & Err.Number: Err.Clear
End Sub
