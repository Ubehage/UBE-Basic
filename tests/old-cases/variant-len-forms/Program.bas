' Len and LenB of every kind of Variant: a local, a module's (also with the module's name), a record's member, an
' element, an element of a record's array, a Function's value, a member of a Function's record. The values equal
' VB6's (measured 2026-12-15).
Attribute VB_Name = "Module1"
Option Explicit
Private Type R
  V As Variant
  W(2) As Variant
End Type
Public G As Variant
Dim T As R
Dim TA(2) As R
Dim A(2) As Variant
Function F() As Variant
  F = "xyz"
End Function
Function FR() As R
  FR.V = "ab"
End Function
Sub Main()
  Dim V As Variant
  V = "abcd": G = "ab": T.V = "abc": A(1) = "a": TA(1).V = "abcde": T.W(1) = "qq"
  Console.Show
  Console.WriteLine CStr(Len(V)) & " " & CStr(Len(G)) & " " & CStr(Len(T.V)) & " " & CStr(Len(A(1))) & " " & CStr(Len(F())) & " " & CStr(Len(TA(1).V)) & " " & CStr(Len(Module1.G)) & " " & CStr(Len(T.W(1))) & " " & CStr(Len(FR().V))
  Console.WriteLine CStr(LenB(V)) & " " & CStr(LenB(T.V)) & " " & CStr(LenB(A(1))) & " " & CStr(LenB(F())) & " " & CStr(LenB(FR().V))
End Sub
