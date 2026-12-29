Option Explicit
' Linux's version (Linux has no kernel32): libc's memmove, bzero and strlen. strlen reads a String's UTF-16 bytes
' as text, so it counts 1 for "abcd" (the next byte is 0); "" is left out (strlen of no address fails).
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memmove" (Dest As Any, Src As Any, ByVal Length As Long)
Private Declare Function lstrlenW Lib "libc.so.6" Alias "strlen" (ByVal P As Any) As Long
Private Declare Function LenW Lib "libc.so.6" Alias "strlen" (P As Integer) As Long
Private Declare Sub ZeroMemory Lib "libc.so.6" Alias "bzero" (Optional Dest As Any, Optional ByVal Length As LongPtr)
Private Type TP
  A As Long
  B As Integer
End Type

Function Twice(ByVal N As Long) As Long
  Twice = N * 2
End Function

Function MakeTP() As TP
  MakeTP.A = 31
  MakeTP.B = 32
End Function

Sub Main()
  Console.Show
  Dim S As String, L As Long, LL As LongLong, T As TP, Big As Long128, Other As Long128
  Dim Q() As Long
  S = "ab"
  CopyMemory L, ByVal S, 4
  Console.WriteLine "s " & Hex$(L)
  Console.WriteLine "len " & lstrlenW("abcd") & " " & lstrlenW(S & "c") & " " & lstrlenW(ByVal S)
  L = -5
  LL = 1
  CopyMemory LL, (L * 2), 8
  Console.WriteLine "ll " & LL
  CopyMemory LL, L * 3, 8
  Console.WriteLine "ll3 " & LL
  CopyMemory L, Twice(21), 4
  Console.WriteLine "fn " & L
  CopyMemory T, MakeTP(), LenB(T)
  Console.WriteLine "rec " & T.A & " " & T.B
  CopyMemory T.A, 5&, 4
  Console.WriteLine "member " & T.A
  ReDim Q(2)
  Q(1) = 77
  CopyMemory L, Q(1), 4
  Console.WriteLine "dyn " & L
  Big = 123456789012345678901234567890
  CopyMemory Other, Big, 16
  Console.WriteLine "big " & Other
  Console.WriteLine "lenw " & LenW(ByVal StrPtr(S))
  L = 7
  ZeroMemory L, 4
  Console.WriteLine "zero " & L
  L = 9
  PublicCopy L, 4&, 4
  Console.WriteLine "public " & L
  Dim V As Variant, VW As Variant, VA(2) As Variant, I As Integer
  V = 70000&
  CopyMemory I, V, 2
  CopyMemory LL, ByVal (VarPtr(V) + 8), 8
  Console.WriteLine "variant " & I & " " & LL
  CopyMemory VW, V, 16
  Console.WriteLine "vcopy " & VW & " " & VarType(VW)
  CopyMemory I, V + 1, 2
  Console.WriteLine "vexpr " & I
  VA(1) = 5
  CopyMemory L, VA(1), 4
  Console.WriteLine "velem " & L
End Sub
