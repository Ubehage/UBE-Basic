'A Decimal where a number goes (0.0.273): math functions, Oct, Hex, IsNumeric, TypeName, an array index, Space,
'Left$, Mid$, Chr$, String$, Select Case, IIf, If, Not, CBool, CDate, CCur, CSng, a Long, text, Dates, Booleans and
'Empty mixed in.
Option Explicit

'Returns text as a Decimal.
Function D(ByVal T As String) As Variant
  D = CDec(T)
End Function

'Writes a value with its VarType, or null.
Sub W(ByVal Label As String, V As Variant)
  If IsNull(V) Then
    Console.WriteLine Label & " null"
  Else
    Console.WriteLine Label & " " & VarType(V) & " " & Replace(CStr(V), ",", ".")
  End If
End Sub

'Uses Decimals in every place.
Sub Main()
  Dim X As Variant, A(10) As Long, S As String, K As Long
  Console.Show
  On Error Resume Next
  X = D("2.25")
  W "sqr", Sqr(X)
  W "log", Log(X)
  W "exp", Exp(X)
  W "sin", Sin(X)
  W "atn", Atn(X)
  W "oct", Oct(D("8.5"))
  W "isnum", IsNumeric(X)
  W "typename", TypeName(X)
  W "val", Val(CStr(X))
  A(3) = 7
  W "index", A(D("2.5"))
  W "index2", A(D("3.4"))
  W "space", Len(Space(D("3.5")))
  W "left", Left$("abcdef", D("2.5"))
  W "mid", Mid$("abcdef", D("2.5"), D("1.5"))
  W "chr", Chr$(D("65.4"))
  W "string", String$(D("2.6"), "x")
  Select Case D("1.5")
    Case 1 To 1.4: S = "a"
    Case D("1.5"): S = "b"
    Case Else: S = "c"
  End Select
  W "select", S
  W "iif", IIf(D("0.0000000000000000000000000001"), "t", "f")
  If D("0.1") Then S = "true" Else S = "false"
  W "if", S
  W "not0", Not D("0")
  W "cbool", CBool(D("0.5"))
  W "cdate", CDbl(CDate(D("45000.5")))
  W "ccur", CCur(D("1.23456"))
  W "csng", CSng(D("1.23456789012345678"))
  K = D("7.5")
  W "long=", K
  W "x+str", X + "1.5"
  W "str+x", "1.5" + X
  W "x&", X & "!"
  W "x=str", (X = "2.25")
  W "max x", (D("1") < D("1.0000000000000000000000000001"))
  W "dec + date", D("1.5") + CDate("2020-01-01")
  W "date - dec", CDate("2020-01-01") - D("0.5")
  W "dec * bool", D("1.5") * True
  W "dec + empty", D("1.5") + Empty
  W "neg", -D("0")
  W "hex", Hex(D("255.5"))
  W "round dbl", Round(D("2.675"), 2)
  W "int", Int(D("-2.5")) * 2
End Sub
