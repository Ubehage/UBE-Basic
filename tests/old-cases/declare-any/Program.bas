Option Explicit
'As Any and ByVal written before an argument (VB6's output of the same program, measured 2026-12-18).
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal Length As Long)
Private Declare Sub FillMemory Lib "kernel32" Alias "RtlFillMemory" (Dest As Any, ByVal Length As Long, ByVal Fill As Byte)
Private Declare Function lstrlenW Lib "kernel32" (ByVal P As Any) As Long
Private Declare Sub CopyLong Lib "kernel32" Alias "RtlMoveMemory" (Dest As Long, Src As Long, ByVal Length As Long)

Private Type TP
  A As Long
  B As Integer
  C As Double
End Type

Sub Main()
  Console.Show
  Dim L1 As Long, L2 As Long, I As Integer, D As Double, B As Byte
  Dim T1 As TP, T2 As TP
  Dim A(3) As Long, C(3) As Long
  Dim Bo As Boolean, Cu As Currency, Dt As Date, W As String
  Dim V As Variant, VW As Variant
  L1 = 123456
  CopyMemory L2, L1, 4
  Console.WriteLine "a " & L2
  CopyMemory L2, 77&, 4
  Console.WriteLine "b " & L2
  CopyMemory L2, 5, 2
  Console.WriteLine "c " & L2
  I = -2
  CopyMemory L2, I, 2
  Console.WriteLine "d " & L2
  T1.A = 9: T1.B = 8: T1.C = 2
  CopyMemory T2, T1, LenB(T1)
  Console.WriteLine "e " & T2.A & " " & T2.B & " " & T2.C
  A(1) = 11: A(2) = 22
  CopyMemory C(0), A(1), 8
  Console.WriteLine "f " & C(0) & " " & C(1)
  CopyMemory ByVal VarPtr(L2), ByVal VarPtr(L1), 4
  Console.WriteLine "g " & L2
  FillMemory B, 1, 200
  Console.WriteLine "h " & B
  D = 1.5
  CopyMemory L2, D, 4
  Console.WriteLine "i " & L2
  V = 3.25
  CopyMemory VW, V, 16
  Console.WriteLine "j " & VW & " " & VarType(VW)
  CopyMemory L2, L1 + 1, 4
  Console.WriteLine "k " & L2
  W = "abcd"
  Console.WriteLine "l " & lstrlenW(StrPtr(W))
  FillMemory ByVal VarPtr(L2), 2, 0
  Console.WriteLine "m " & L2
  L1 = 42
  CopyLong L2, ByVal VarPtr(L1), 4
  Console.WriteLine "n " & L2
  Bo = True
  CopyMemory L2, Bo, 2
  Console.WriteLine "q1 " & L2
  Cu = 1.5
  CopyMemory L2, Cu, 4
  Console.WriteLine "q2 " & L2
  Dt = 2
  CopyMemory Cu, Dt, 8
  CopyMemory Dt, Cu, 8
  Console.WriteLine "q3 " & CDbl(Dt)
  L2 = 0
  FillMemory ByVal VarPtr(L2), ByVal 2, 1
  Console.WriteLine "r " & L2
End Sub
