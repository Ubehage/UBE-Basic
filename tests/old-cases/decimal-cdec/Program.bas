Option Explicit

Sub Show(ByVal Label As String, V As Variant)
  Console.WriteLine Label & " " & VarType(V) & " " & TypeName(V) & " [" & CStr(V) & "] [" & Str(V) & "] [" & V & "]"
End Sub

Sub Try(ByVal Label As String, ByVal Text As String)
  Dim V As Variant
  On Error Resume Next
  V = CDec(Text)
  If (Err.Number <> 0) Then
    Console.WriteLine Label & " error " & Err.Number & " " & VarType(V)
  Else
    Show Label, V
  End If
End Sub

Sub Main()
  Dim V As Variant, B As Byte, I As Integer, L As Long, S As Single, F As Double, C As Currency, T As Date, E As Variant
  Console.Show
  On Error Resume Next
  B = 200: I = -300: L = 123456789: S = 1.25: F = 0.1: C = 12.3456: T = #1/2/2000 6:00:00 AM#
  Show "byte", CDec(B)
  Show "integer", CDec(I)
  Show "long", CDec(L)
  Show "single", CDec(S)
  Show "single2", CDec(CSng(1.1))
  Show "single3", CDec(CSng(16777217))
  Show "double", CDec(F)
  Show "double2", CDec(1 / 3)
  Show "double3", CDec(123456789012345.6)
  Show "double4", CDec(1E+20)
  Show "double5", CDec(1E-20)
  Show "double6", CDec(2 ^ 60)
  Show "double7", CDec(-2.5)
  Show "double8", CDec(1E-29)
  Show "double9", CDec(1.23456789012345E-15)
  Show "double10", CDec(7.92281625142643E+28)
  Show "currency", CDec(C)
  Show "currency2", CDec(CCur(2.5))
  Show "date", CDec(T)
  Show "true", CDec(True)
  Show "false", CDec(False)
  Show "empty", CDec(E)
  Show "decimal", CDec(CDec(7))
  Try "text", "12345678901234567890123456789"
  Try "text2", "-79228162514264337593543950335"
  Try "text3", "1E5"
  Try "text4", "  -42  "
  Try "text5", "&H10"
  Try "text6", "1234567890123456789012345678.9"
  Try "text7", "0.0000000000000000000000000001"
  Try "text8", "0.00000000000000000000000000015"
  Try "text9", "0.00000000000000000000000000025"
  Try "text10", "0.00000000000000000000000000035"
  Try "text11", "2.5000"
  Try "text12", "1E28"
  Try "text13", "1234567890123456789012345678.95"
  Try "text14", "1234567890123456789012345678.85"
  Try "text15", "12345678901234567890123456789.5"
  Try "text16", "12345678901234567890123456788.5"
  Try "text17", "0.1234567890123456789012345678901"
  Try "text18", "7.92281625142643375935439503355"
  Try "text19", "7.92281625142643375935439503345"
  Try "text20", "-0.00000000000000000000000000006"
  Try "text21", "1E-29"
  Try "text22", "0.5E-28"
  Try "text23", "+3"
  Try "text24", ".5"
  Try "text25", "5."
  Try "text26", "1e+2"
  Try "text27", "100.00"
  Try "text28", "-0"
  Try "text29", "-0.5"
  Try "over", "79228162514264337593543950336"
  Try "over2", "79228162514264337593543950335.5"
  Try "over3", "1E29"
  Try "over4", "123456789012345678901234567890"
  Try "bad", "abc"
  Try "bad2", ""
  Try "bad3", " "
  Try "bad4", "1.2.3"
  Err.Clear
  E = Null
  V = CDec(E)
  Console.WriteLine "null " & Err.Number
  Err.Clear
  V = CDec(1E+30)
  Console.WriteLine "big double " & Err.Number
  Err.Clear
  V = CDec(7.92281625142644E+28)
  Console.WriteLine "big double2 " & Err.Number
  Err.Clear
  V = CDec(-1E+30)
  Console.WriteLine "big double3 " & Err.Number
  Err.Clear
  V = 5
  V = CDec("x")
  Console.WriteLine "kept " & VarType(V) & " " & V
  Err.Clear
  Console.WriteLine "isnumeric " & IsNumeric(CDec(5)) & " " & IsNumeric(CDec(0))
  Console.WriteLine "len " & Len(CDec("1.5")) & " " & Len(CDec(-1000))
End Sub
