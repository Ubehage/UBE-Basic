Option Explicit

Function D(ByVal T As String) As Variant
  D = CDec(T)
End Function

Sub Show(ByVal Label As String, V As Variant)
  If IsNull(V) Then
    Console.WriteLine Label & " null"
  Else
    Console.WriteLine Label & " " & VarType(V) & " " & CStr(V)
  End If
End Sub

Sub Op(ByVal Label As String, A As Variant, ByVal Which As String, B As Variant)
  Dim R As Variant
  On Error Resume Next
  Select Case Which
    Case "+": R = A + B
    Case "-": R = A - B
    Case "*": R = A * B
    Case "/": R = A / B
  End Select
  If (Err.Number <> 0) Then
    Console.WriteLine Label & " " & Which & " err " & Err.Number
    Err.Clear
  Else
    Show Label & " " & Which, R
  End If
End Sub

Sub AllOps(ByVal Label As String, A As Variant, B As Variant)
  Op Label, A, "+", B
  Op Label, A, "-", B
  Op Label, A, "*", B
  Op Label, A, "/", B
End Sub

Sub Main()
  Dim X As Variant, Y As Variant, Max As Variant, Tiny As Variant
  Console.Show
  X = D("1.5")
  'Types on the right and on the left.
  AllOps "byte", X, CByte(2)
  AllOps "int", X, CInt(2)
  AllOps "long", X, CLng(2)
  AllOps "single", X, CSng(2.5)
  AllOps "double", X, CDbl(2.5)
  AllOps "currency", X, CCur(2.5)
  AllOps "date", X, CDate(36527)
  AllOps "string", X, "2"
  AllOps "bool", X, True
  AllOps "empty", X, Empty
  AllOps "null", X, Null
  AllOps "dec", X, D("0.25")
  AllOps "rbyte", CByte(2), X
  AllOps "rint", CInt(2), X
  AllOps "rlong", CLng(2), X
  AllOps "rsingle", CSng(2.5), X
  AllOps "rdouble", CDbl(2.5), X
  AllOps "rcurrency", CCur(2.5), X
  AllOps "rdate", CDate(36527), X
  AllOps "rstring", "2", X
  AllOps "rbool", True, X
  AllOps "rempty", Empty, X
  AllOps "rnull", Null, X
  'Values.
  Op "a1", D("0.1"), "+", D("0.2")
  Op "a2", D("1.10"), "+", CLng(1)
  Op "a3", D("1"), "-", D("1.000")
  Op "a4", D("5"), "-", D("5")
  Op "a5", D("-2.5"), "+", D("2.5")
  Max = D("79228162514264337593543950335")
  Op "o1", Max, "+", CLng(1)
  Op "o2", -Max, "-", CLng(1)
  Op "o3", Max, "+", D("0.4")
  Op "o4", Max, "+", D("0.5")
  Op "o5", Max, "+", D("0.6")
  Op "o6", Max, "-", D("0.5")
  Op "o7", Max, "*", CLng(2)
  Op "o8", Max, "/", D("0.5")
  Op "o9", Max, "*", D("0.5")
  Op "o10", D("7922816251426433759354395033.5"), "+", D("0.5")
  Op "o11", D("7922816251426433759354395033.5"), "+", D("0.25")
  Op "o12", D("7922816251426433759354395034.5"), "+", D("0.0")
  Op "o13", D("1"), "+", CDbl(1E+30)
  Op "o14", D("1"), "*", CDbl(1E+30)
  Op "d1", D("1"), "/", D("3")
  Op "d2", D("2"), "/", D("3")
  Op "d3", D("10"), "/", D("3")
  Op "d4", D("1"), "/", D("7")
  Op "d5", D("100"), "/", D("7")
  Op "d6", D("-2"), "/", D("3")
  Op "d7", D("1") / D("3"), "*", D("3")
  Op "d8", D("1"), "/", D("0")
  Op "d9", D("0"), "/", D("0")
  Op "d10", D("6"), "/", D("2")
  Op "d11", D("1"), "/", D("8")
  Op "d12", D("1"), "/", D("0.0000000000000000000000000001")
  Op "d13", D("0.0000000000000000000000000001"), "/", D("2")
  Op "d14", D("0.0000000000000000000000000003"), "/", D("2")
  Op "d15", D("1.5"), "/", D("0.5")
  Op "d16", Max, "/", D("10")
  Op "d17", Max, "/", Max
  Op "d18", D("2"), "/", D("3.0000")
  Op "d19", D("1"), "/", D("9")
  Op "d20", D("7"), "/", D("7.000")
  Op "d21", D("1"), "/", CDbl(0)
  Op "d22", D("0.1"), "/", D("3")
  Op "d23", D("12345678901234567890"), "/", D("0.001")
  Tiny = D("0.0000000000000000000000000001")
  Op "m1", Tiny, "*", D("0.1")
  Op "m2", Tiny, "*", D("0.5")
  Op "m3", D("0.0000000000000000000000000003"), "*", D("0.5")
  Op "m4", D("12345678901234.5678"), "*", D("98765432109876.5432")
  Op "m5", D("1.10"), "*", D("2.20")
  Op "m6", D("0.00001"), "*", D("0.00001")
  Op "m7", D("1.5"), "*", D("-2")
  Op "m8", D("0"), "*", D("-2")
  Op "m9", D("-0.0000000000000001"), "*", D("0.0000000000000001")
  Op "m10", D("3.3333333333333333333333333333"), "*", D("3")
  Op "m11", D("12345678901234567890.123456789"), "*", D("1000000000")
  Op "m12", D("12345678901234567890.123456789"), "*", D("10000000000")
  Op "m13", D("1.0000000000000000000000000001"), "*", D("1.0000000000000000000000000001")
  Op "m14", D("2.5"), "*", D("0.0000000000000000000000000001")
  Op "m15", D("3.5"), "*", D("0.0000000000000000000000000001")
  Op "m16", D("0.25"), "*", D("0.0000000000000000000000000001")
  Y = -X
  Show "neg", Y
  Y = -D("0")
  Show "neg0", Y
  Y = -Max
  Show "negmax", Y
  Y = -(-Max)
  Show "negneg", Y
  Op "s1", D("0.1"), "+", CDbl(0.2)
  Op "s2", D("1"), "+", CSng(0.1)
  Op "s3", D("1"), "+", "0.5"
  Op "s4", D("1"), "+", "abc"
  Op "s6", D("1"), "+", CDate(0.5)
  Op "s7", D("1.25"), "*", CCur(922337203685477)
  Op "s8", D("1"), "/", CCur(3)
  Op "s9", CCur(1), "/", D("3")
  Op "s10", CLng(7), "/", D("2")
  Op "s11", CInt(7), "/", CInt(2)
End Sub
