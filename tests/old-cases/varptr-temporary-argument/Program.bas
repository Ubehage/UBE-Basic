Attribute VB_Name = "Program"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, ByVal Source As LongPtr, ByVal Length As LongPtr)

Const C As Long = 77
Dim Calls As Long

'A Long, counting its calls.
Function F() As Long
  Calls = Calls + 1
  F = 1234
End Function

'The Long at P plus Offset, read by the DLL.
Function Peek4(ByVal P As LongPtr, Optional ByVal Offset As Long = 0) As Long
  Dim R As Long
  CopyMemory R, P + Offset, 4
  Peek4 = R
End Function

'The Integer at P.
Function Peek2(ByVal P As LongPtr) As Integer
  Dim R As Integer
  CopyMemory R, P, 2
  Peek2 = R
End Function

'The Double at P.
Function PeekD(ByVal P As LongPtr) As Double
  Dim R As Double
  CopyMemory R, P, 8
  PeekD = R
End Function

'Writes 99 at P.
Sub Put4(ByVal P As LongPtr)
  PokeLong P, 99
End Sub

'Twice a number.
Function Twice(ByVal X As Long) As Long
  Twice = X * 2
End Function

'Reads the Long at P, then raises error 5.
Function Boom(ByVal P As LongPtr) As Long
  Boom = Peek4(P)
  Err.Raise 5
End Function

Sub Main()
  Dim L As Long, I As Integer, R As Long, RI As Integer, RD As Double, V As Variant, K As Integer
  Console.Show
  On Error Resume Next
  L = 41: I = 9: V = 5
  R = 0: CopyMemory R, VarPtr(L + 1), 4: Console.WriteLine "decl L+1 " & R
  R = 0: CopyMemory R, VarPtr(5&), 4: Console.WriteLine "decl 5& " & R
  RI = 0: CopyMemory RI, VarPtr(5), 2: Console.WriteLine "decl 5 " & RI
  RD = 0: CopyMemory RD, VarPtr(2.5), 8: Console.WriteLine "decl 2.5 " & RD
  R = 0: CopyMemory R, VarPtr(C), 4: Console.WriteLine "decl C " & R
  R = 0: CopyMemory R, VarPtr((L)), 4: Console.WriteLine "decl (L) " & R
  Calls = 0: R = 0: CopyMemory R, VarPtr(F()), 4: Console.WriteLine "decl F() " & R & " calls " & Calls
  Console.WriteLine "own L+1 " & Peek4(VarPtr(L + 1)) & " own I+1 " & Peek2(VarPtr(I + 1)) & " own 2.5 " & PeekD(VarPtr(2.5))
  Console.WriteLine "own (L) " & Peek4(VarPtr((L))) & " own C " & Peek4(VarPtr(C)) & " own F " & Peek4(VarPtr(F()))
  Console.WriteLine "nested " & Twice(Peek4(VarPtr(L + 1))) & " " & Peek4(VarPtr(Twice(L)))
  K = 0: CopyMemory K, VarPtr(V + 1), 2: Console.WriteLine "variant vt " & K
  Console.WriteLine "variant value " & Peek4(VarPtr(V + 1), 8)
  Put4 VarPtr((L)): Console.WriteLine "copy written, L " & L
  Put4 VarPtr(L): Console.WriteLine "variable written, L " & L
  Console.WriteLine "e " & Err.Number
  L = 2147483647
  R = 0: CopyMemory R, VarPtr(L + 1), 4: Console.WriteLine "overflow " & Err.Number & " " & R
  Err.Clear
  L = 7
  R = Boom(VarPtr(L * 3)): Console.WriteLine "raised " & Err.Number
End Sub
