' Linux's version (Linux has no kernel32's GetExitCodeProcess): a parameter without ByVal gets the variable's
' address (libm's frexp writes the exponent of 96 = 0.75 * 2^7 through it: 7), and a Long -1 reaches the library
' as the full 64-bit -1 (libc's labs takes a 64-bit long: labs(-1) is 1 only when all 64 bits are -1's).
Declare Function SplitOf Lib "libm.so.6" Alias "frexp" (ByVal X As Double, Exponent As Long) As Double
Declare Function AbsOf Lib "libc.so.6" Alias "labs" (ByVal Number As Long) As LongLong
Function Main() As Long
  Dim Code As Long
  If AbsOf(-1) = 1 Then
    If SplitOf(96, Code) = 0.75 Then Main = Code
  End If
End Function
