' IsNumeric and IsDate of Variants and typed values, and VarType's constants vbEmpty to vbArray (0.0.102),
' as VB6 (measured 2026-12-11). Text is read by UBE's rules, not the PC's (owner, 2026-12-11), so VB6's
' locale cases (".5", "1,000", "4-", "(4)", "1/2/2001") are left out, and "1d5" (UBE reads no D exponent yet).
Option Explicit
Private Sub T(ByVal Title As String, V As Variant)
  On Error Resume Next
  Err.Clear
  Console.WriteLine Title & ": IsNumeric=" & IsNumeric(V) & " IsDate=" & IsDate(V) & " err=" & Err.Number
End Sub
Sub Main()
  Console.Show
  Dim V As Variant, N As Variant, I As Integer, B As Byte, S As String, D As Date, C As Currency
  V = Empty: T "Empty", V
  V = Null: T "Null", V
  I = 5: V = I: T "Int 5", V
  B = 5: V = B: T "Byte 5", V
  V = 2.5: T "Dbl 2.5", V
  C = 2: V = C: T "Cur 2", V
  V = True: T "True", V
  V = #1/2/2001#: T "Date", V
  V = "12": T "Str 12", V
  V = " 12 ": T "Str sp12sp", V
  V = "": T "Str empty", V
  V = "abc": T "Str abc", V
  V = "&H10": T "Str &H10", V
  V = "1e5": T "Str 1e5", V
  V = "-3": T "Str -3", V
  V = "12abc": T "Str 12abc", V
  V = "2001-01-02": T "Str 2001-01-02", V
  V = "True": T "Str True", V
  V = "&O17": T "Str &O17", V
  V = "+4": T "Str +4", V
  N = Null
  Console.WriteLine "typed: IsNumeric(5)=" & IsNumeric(5) & " IsNumeric(""5"")=" & IsNumeric("5") & " IsDate(5)=" & IsDate(5) & " IsNumeric(N)=" & IsNumeric(N)
  D = #1/2/2001#: S = "x": N = Null
  Console.WriteLine "typed: IsDate(D)=" & IsDate(D) & " IsNumeric(D)=" & IsNumeric(D) & " IsNumeric(S)=" & IsNumeric(S) & " IsDate(N)=" & IsDate(N)
  Console.WriteLine "consts: " & vbEmpty & " " & vbNull & " " & vbInteger & " " & vbLong & " " & vbSingle & " " & vbDouble & " " & vbCurrency & " " & vbDate & " " & vbString & " " & vbObject & " " & vbError & " " & vbBoolean & " " & vbVariant & " " & vbDataObject & " " & vbDecimal & " " & vbByte & " " & vbLongLong & " " & vbUserDefinedType & " " & vbArray & " " & TypeName(vbArray)
End Sub
