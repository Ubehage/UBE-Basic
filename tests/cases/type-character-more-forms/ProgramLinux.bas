Attribute VB_Name = "Module1"
' Linux's version (Linux has no kernel32's GetTickCount): the Declare GetTickCount& is libc's getpid; the rest is the
' Windows version's.
Option Explicit
Private Declare Function GetTickCount& Lib "libc.so.6" Alias "getpid" ()
Private Type R
  X As Integer
End Type
Const A% = 1, B$ = "b", C& = 3
Enum E
  M1
  M2&
End Enum

Property Get P$()
  P$ = "pp"
End Property

Function Twice&(ByVal N&)
  Twice = N& * 2
End Function

Sub Main()
  Dim I As Integer
  Dim Arr() As Integer
  Dim S$, V%, W As Integer
  Dim T As R
  Console.Show
  Console.WriteLine TypeName(GetTickCount&) & TypeName(GetTickCount) & " " & P$ & TypeName(P)
  For I% = 1 To 2
  Next I%
  ReDim Arr%(5)
  Arr%(5) = 9
  Console.WriteLine CStr(I%) & " " & CStr(UBound(Arr%)) & " " & CStr(Arr(5))
  Erase Arr%
  S$ = "x"
  Mid$(S$, 1, 1) = "y"
  V% = 2
  Console.WriteLine S$ & CStr(Len(S$)) & " " & TypeName(V%) & CStr(Len(W%)) & " " & CStr(VarPtr(V%) <> 0)
  With T
    .X% = 3
    Console.WriteLine CStr(.X%) & CStr(T.X%)
  End With
  Console.WriteLine CStr(A%) & B$ & CStr(C&) & " " & CStr(M2&) & CStr(E.M2&) & " " & CStr(Twice&(4)) & CStr(Twice(5))
End Sub
