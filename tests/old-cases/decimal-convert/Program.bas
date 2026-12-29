Option Explicit

Sub Whole(ByVal Text As String)
  Dim D As Variant, Line As String
  On Error Resume Next
  D = CDec(Text)
  Line = "whole " & Text & ":"
  Line = Line & " " & CByte(D) & "/" & Err.Number: Err.Clear
  Line = Line & " " & CInt(D) & "/" & Err.Number: Err.Clear
  Line = Line & " " & CLng(D) & "/" & Err.Number: Err.Clear
  Console.WriteLine Line
End Sub

Sub Main()
  Dim D As Variant, V As Variant, B As Byte, I As Integer, L As Long, S As Single, F As Double, C As Currency, T As Date, Z As String, Q As Boolean
  Console.Show
  On Error Resume Next
  Whole "2.5"
  Whole "3.5"
  Whole "-2.5"
  Whole "-3.5"
  Whole "0.5"
  Whole "1.5"
  Whole "-0.5"
  Whole "255.5"
  Whole "254.5"
  Whole "32767.5"
  Whole "-32768.5"
  Whole "2147483647.5"
  Whole "2.4999999999999999999999999999"
  Whole "2.5000000000000000000000000001"
  D = CDec("2.5")
  Console.WriteLine "to " & CSng(D) & " " & CDbl(D) & " " & CCur(D) & " " & CBool(D) & " " & CDate(D) & " " & CStr(D)
  Console.WriteLine "bool " & CBool(CDec(0)) & " " & CBool(CDec("0.0000000000000000000000000001")) & " " & CBool(CDec(-3))
  Console.WriteLine "currency " & CCur(CDec("2.00005")) & " " & CCur(CDec("2.00015")) & " " & CCur(CDec("2.000051")) & " " & CCur(CDec("-2.00005")) & " " & CCur(CDec("-2.00015")) & " " & CCur(CDec("922337203685477.5807"))
  Err.Clear
  C = CDec("922337203685477.58075")
  Console.WriteLine "currency2 " & Err.Number & " " & C
  Err.Clear
  C = CDec("922337203685477.58085")
  Console.WriteLine "currency3 " & Err.Number & " " & C
  Err.Clear
  Console.WriteLine "double " & (CDbl(CDec("0.1")) = 0.1) & " " & (CDbl(CDec("0.3")) = 0.3) & " " & CDbl(CDec("79228162514264337593543950335")) & " " & CDbl(CDec("-0.0000000000000000000000000001"))
  Console.WriteLine "single " & CSng(CDec("0.1")) & " " & (CSng(CDec("16777217")) = 16777216) & " " & (CSng(CDec("16777219")) = 16777220) & " " & CSng(CDec("79228162514264337593543950335"))
  Console.WriteLine "date " & CDate(CDec("36527.25")) & " " & CDate(CDec(-1))
  Err.Clear
  T = CDec("2958466")
  Console.WriteLine "date2 " & Err.Number
  Err.Clear
  B = CDec("7.5"): I = CDec("-7.5"): L = CDec("1234567.5"): S = CDec("0.25"): F = CDec("0.1"): C = CDec("1.23456"): T = CDec(2): Z = CDec("-0.50"): Q = CDec(5)
  Console.WriteLine "stores " & B & " " & I & " " & L & " " & S & " " & F & " " & C & " " & T & " " & Z & " " & Q
  Err.Clear
  L = 7
  L = CDec("12345678901")
  Console.WriteLine "store over " & Err.Number & " " & L
  Err.Clear
  B = 9
  B = CDec("-1")
  Console.WriteLine "store over2 " & Err.Number & " " & B
  Err.Clear
  D = CDec(5)
  Console.WriteLine "equal " & (D = 5) & " " & (D = CDec("5.000")) & " " & (D = "5") & " " & (D = 5.0000001) & " " & (CDec(0.1) = 0.1) & " " & (D = True) & " " & (CDec(-1) = True) & " " & (D = CCur(5))
  Console.WriteLine "order " & (D < 6) & " " & (D > CDec("4.9999999999999999999999999999")) & " " & (D <= 5) & " " & (D >= 5.5) & " " & (D <> 5) & " " & (CDec("-0.5") < 0) & " " & (CDec(1) > CDec("0.9999999999999999999999999999"))
  V = Empty
  Console.WriteLine "empty " & (CDec(0) = V) & " " & (CDec(1) > V) & " " & (V < CDec("0.0000000000000000000000000001"))
  V = Null
  Console.WriteLine "null " & IsNull(D = V) & " " & IsNull(V < D)
  V = "6"
  Console.WriteLine "text " & (D < V) & " " & (D = "5") & " " & (D < "40")
  V = CDec("79228162514264337593543950335")
  Console.WriteLine "large " & (V > 7.9228162514264E+28) & " " & (V < 1E+30) & " " & (V > -1E+30) & " " & (V = CDec("79228162514264337593543950335"))
  If CDec(2) Then Console.WriteLine "if true"
  If CDec(0) Then Console.WriteLine "if wrong" Else Console.WriteLine "if false"
  Select Case CDec("2.5")
    Case 2: Console.WriteLine "case 2"
    Case 2.5: Console.WriteLine "case 2.5"
    Case Else: Console.WriteLine "case else"
  End Select
  Console.WriteLine "hex " & Hex(CDec(255)) & " " & Oct(CDec(8)) & " " & Hex(CDec("255.5")) & " " & Hex(CDec(-1)) & " " & Hex(CDec("4294967296"))
  Console.WriteLine "concat " & CDec("0.5") & "|" & (CDec(-2) & "") & "|" & ("x" & CDec("1.10"))
End Sub
