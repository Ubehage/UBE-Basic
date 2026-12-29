' Linux's version (Linux has no kernel32): strlen in the C library reads the String's UTF-16 bytes, so it counts
' 1 (the first unit is below 256, the next byte is 0). Strings made for a library are freed after each call, and
' a variable passed is not copied: three million calls in a program that may use only 32 MB.
Option Explicit
Private Declare Function strlen Lib "libc.so.6" (ByVal Text As String) As Long

Function Main() As Long
  Dim S As String
  Dim I As Long
  Dim Total As Long
  S = "some text"
  For I = 1 To 1000000
    Total = Total + strlen(S & "!") + strlen(I) + strlen(S)
  Next I
  If (Total = 3000000) Then Main = 7
End Function
