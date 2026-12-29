' Linux's version (Linux has no kernel32's MulDiv): a million calls of libc's abs with a value that changes each time,
' as MulDiv(I, 2, I) gets one: abs(-I) is I, so abs(-I) - I + 2 is 2 each time.
Declare Function AbsOf Lib "libc.so.6" Alias "abs" (ByVal a As Long) As Long
Function Main() As Long
  Dim I As Long
  Dim N As Long
  For I = 1 To 1000000
    N = N + AbsOf(-I) - I + 2
  Next I
  If N = 2000000 Then Main = 42
End Function
