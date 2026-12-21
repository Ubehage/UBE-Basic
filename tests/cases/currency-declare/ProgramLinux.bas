' Linux's version (Linux has no oleaut32 and its VarCy routines): libc's and libm's routines on 64-bit whole numbers show the
' same thing: ByVal a Currency goes as its 64-bit whole number of 1/10000ths (llabs, read back as a Currency or as
' that whole number), ByRef as its address (memmove copies 8 bytes from one Currency to another), and a result comes
' back the same way (llabs, and llrint, which makes a Double a whole number: llrint(1.23456 * 10000) as a Currency
' is 1.2346). Linux has no VarCyRound or VarCyCmp; llabs of the largest and smallest-but-one Currency checks all 64
' bits instead.
Declare Function AbsCy Lib "libc.so.6" Alias "llabs" (ByVal Value As Currency) As Currency
Declare Function AbsWhole Lib "libc.so.6" Alias "llabs" (ByVal Value As Currency) As LongLong
Declare Function RoundCy Lib "libm.so.6" Alias "llrint" (ByVal Value As Double) As Currency
Declare Sub CopyCy Lib "libc.so.6" Alias "memmove" (ByRef Target As Currency, ByRef Source As Currency, ByVal Length As LongPtr)
Sub Main()
  Console.Show
  Dim C As Currency, X As Currency
  Console.WriteLine "abs " & AbsCy(-1.0002@) & " " & AbsCy(1.0002@) & " " & AbsCy(0)
  Console.WriteLine "abs big " & AbsCy(922337203685477.5807@) & " " & AbsCy(-922337203685477.5807@)
  Console.WriteLine "whole " & AbsWhole(0.0001@) & " " & AbsWhole(-2.5@)
  Console.WriteLine "fromr8 " & RoundCy(1.23456 * 10000) & " " & RoundCy(-2.5 * 10000)
  X = 30370004.9997@
  CopyCy C, X, 8
  Console.WriteLine "copy " & C & " " & X
  X = -922337203685477.5807@
  CopyCy C, X, 8
  Console.WriteLine "copy big " & C
End Sub
