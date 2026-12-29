' Strings made for a DLL are freed after each call, and a variable passed is not copied: two million calls in a
' program that may commit only 32 MB.
Option Explicit
Private Declare Function lstrlenW Lib "kernel32" (ByVal Text As String) As Long

Function Main() As Long
  Dim S As String
  Dim I As Long
  Dim Total As Long
  S = "some text"
  For I = 1 To 1000000
    Total = Total + lstrlenW(S & "!") + lstrlenW(I) + lstrlenW(S)
  Next I
  If (Total = (10000000 + 5888896 + 9000000)) Then Main = 7
End Function
