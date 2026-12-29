Attribute VB_Name = "Module1"
' VB6's built-in functions that are no intrinsics may stand as a statement, with or without Call; their value is
' thrown away, an error in them is raised as in any statement (VB6, measured 2026-12-13; owner: "Allow them, like
' VB6"). (0.0.139)
Option Explicit

Sub Main()
  Dim S As String, V As Variant, D As Date, L As Long, A(1) As String
  Console.Show
  S = "abc"
  V = 5
  D = DateSerial(2026, 12, 13)
  A(0) = "x"
  UCase S
  LCase$ S
  Left S, 1
  Right$ S, 2
  Trim " a "
  LTrim S
  RTrim$ S
  Space 3
  Chr 65
  ChrW$ 66
  Asc "a"
  AscW S
  InStr S, "b"
  InStrRev S, "b"
  StrComp S, "b"
  StrReverse S
  Replace S, "a", "b"
  Hex 255
  Join A
  Val "12"
  Str 5
  StrConv S, vbFromUnicode
  Sqr 4
  Round 1.5
  Year D
  VarType V
  IsNumeric V
  VarPtr L
  StrPtr S
  Call UCase(S)
  Call Mid(S, 2)
  Call Mid$(S, 1, 1)
  Call Replace(S, "a", "b")
  Call InStr(S, "c")
  Call VarPtr(L)
  Call Sqr(9)
  Console.WriteLine "S is still " & S
  On Error Resume Next
  Chr -1
  Console.WriteLine "Chr -1: " & Err.Number
  Err.Clear
  Call Left(S, -1)
  Console.WriteLine "Call Left(S, -1): " & Err.Number
  Err.Clear
  Sqr -1
  Console.WriteLine "Sqr -1: " & Err.Number
  Err.Clear
  V = Null
  UCase V
  Console.WriteLine "UCase Null: " & Err.Number
  Console.WriteLine "done"
End Sub
