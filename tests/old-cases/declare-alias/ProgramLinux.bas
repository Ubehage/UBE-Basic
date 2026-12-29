' Linux's version (Linux has no kernel32): Alias names the function in the library, here libm's frexp under the
' name SplitOf, and frexp writes its exponent through a ByRef Long (as GetExitCodeProcess writes the exit code).
' frexp(2^258) is 0.5 * 2^259, so the exponent is 259, as the Windows version's 259; it is shown minus 256, as an
' exit code is 8 bits on Linux. Linux's form of "the library's name in any case": file names have case on Linux, so
' "LIBM.SO.6" is no library (error 53), while "libm.so.6" is.
Declare Function SplitOf Lib "libm.so.6" Alias "frexp" (ByVal X As Double, ByRef Exponent As Long) As Double
Declare Function SplitUpper Lib "LIBM.SO.6" Alias "frexp" (ByVal X As Double, ByRef Exponent As Long) As Double
Function Main() As Long
  Dim Code As Long
  Dim Other As Long
  On Error Resume Next
  Call SplitUpper(8, Other)
  If (Err.Number <> 53) Or (Other <> 0) Then Exit Function
  Err.Clear
  If SplitOf(2 ^ 258, Code) = 0.5 Then Main = (Code - 256)
End Function
