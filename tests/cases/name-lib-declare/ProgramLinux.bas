' Linux's version (Linux has no kernel32's GetTickCount): the Function named Lib is libc's getpid, never 0.
' A declared Function named Lib (Declare Function Lib Lib ...; 0.0.178), as VB6 takes it.
Option Explicit

Private Declare Function Lib Lib "libc.so.6" Alias "getpid" () As Long

Sub Main()
  Console.Show
  Console.WriteLine "1 " & (Lib() <> 0)
End Sub
