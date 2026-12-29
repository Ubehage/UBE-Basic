Attribute VB_Name = "Module1"
' CLngLng (0.0.138): VB6 has none (64-bit VBA has); it converts as storing into a LongLong does, as CLng does
' for a Long: whole numbers of 64 bits, halves to even, text read with a point, Null error 94, too large error 6.
Option Explicit

Sub Main()
  Dim R As String
  Dim VE As Variant
  Dim VN As Variant
  Dim VS As Variant
  Dim VD As Variant
  Dim VT As Variant
  Dim VBig As Variant
  VN = Null
  VS = "200"
  VD = 2.5
  VT = True
  VBig = 9223372036854775807
  Console.Show
  On Error Resume Next
  Err.Clear
  R = "-"
  R = CLngLng(0)
  Console.WriteLine "CLngLng(0) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(9223372036854775807)
  Console.WriteLine "CLngLng(9223372036854775807) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(-9223372036854775807 - 1)
  Console.WriteLine "CLngLng(-9223372036854775807 - 1) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(9223372036854775807 + 1)
  Console.WriteLine "CLngLng(9223372036854775807 + 1) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(2.5)
  Console.WriteLine "CLngLng(2.5) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(3.5)
  Console.WriteLine "CLngLng(3.5) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(-2.5)
  Console.WriteLine "CLngLng(-2.5) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(True)
  Console.WriteLine "CLngLng(True) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(False)
  Console.WriteLine "CLngLng(False) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(1.5@)
  Console.WriteLine "CLngLng(1.5@) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(12345678901234.5678@)
  Console.WriteLine "CLngLng(12345678901234.5678@) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(9.2233720368547758E+18)
  Console.WriteLine "CLngLng(9.2233720368547758E+18) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(-9.2233720368547758E+18)
  Console.WriteLine "CLngLng(-9.2233720368547758E+18) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(1E+300)
  Console.WriteLine "CLngLng(1E+300) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(#1/2/1900#)
  Console.WriteLine "CLngLng(#1/2/1900#) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("9223372036854775807")
  Console.WriteLine "CLngLng(""9223372036854775807"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("9223372036854775808")
  Console.WriteLine "CLngLng(""9223372036854775808"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("-9223372036854775808")
  Console.WriteLine "CLngLng(""-9223372036854775808"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("&HFFFFFFFFFFFFFFFF")
  Console.WriteLine "CLngLng(""&HFFFFFFFFFFFFFFFF"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("&H7FFFFFFFFFFFFFFF")
  Console.WriteLine "CLngLng(""&H7FFFFFFFFFFFFFFF"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(" 12 ")
  Console.WriteLine "CLngLng("" 12 "") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("1e3")
  Console.WriteLine "CLngLng(""1e3"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("2.5")
  Console.WriteLine "CLngLng(""2.5"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("x")
  Console.WriteLine "CLngLng(""x"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("")
  Console.WriteLine "CLngLng("""") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng("True")
  Console.WriteLine "CLngLng(""True"") " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(VE)
  Console.WriteLine "CLngLng(VE) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(VN)
  Console.WriteLine "CLngLng(VN) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(VS)
  Console.WriteLine "CLngLng(VS) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(VD)
  Console.WriteLine "CLngLng(VD) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(VT)
  Console.WriteLine "CLngLng(VT) " & R & " " & Err.Number
  Err.Clear
  R = "-"
  R = CLngLng(VBig)
  Console.WriteLine "CLngLng(VBig) " & R & " " & Err.Number
  Console.WriteLine VarType(CLngLng(1)) & " " & VarType(CLngLng("1")) & " " & VarType(CLngLng(VS))
End Sub
