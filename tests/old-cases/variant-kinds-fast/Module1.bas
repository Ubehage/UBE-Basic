Attribute VB_Name = "Module1"
'Variant arithmetic and comparison of Bytes, Integers, Longs and Doubles (T41): every pair of values at the edges
'of their types with + - * / and the six comparisons, Not, And, Or, Xor, Eqv and Imp of the whole ones, each result's VarType and value (or the error), a few
'typed values on either side, then a speed part that times Integer +, Double arithmetic and comparisons.
Option Explicit

Private Declare Function GetTickCount Lib "kernel32" () As Long

'A result as its VarType and value, a Boolean as -1 or 0 (its words follow the PC's language in VB6), or the
'error's number.
Private Function Describe(Value As Variant) As String
  If (Err.Number <> 0) Then
    Describe = "e" & CStr(Err.Number)
  ElseIf (VarType(Value) = vbBoolean) Then
    Describe = "11:" & CStr(CLng(Value))
  Else
    Describe = CStr(VarType(Value)) & ":" & CStr(Value)
  End If
  Err.Clear
End Function

Sub Main()
  Dim Values(0 To 8) As Variant
  Dim Names(0 To 8) As String
  Dim A As Long
  Dim B As Long
  Dim R As Variant
  Dim Line As String
  Dim V As Variant
  Dim W As Variant
  Dim I As Long
  Dim Check As Long
  Dim Ticks As Long

  Console.Show
  On Error Resume Next
  Values(0) = CByte(200)
  Names(0) = "b200"
  Values(1) = CByte(100)
  Names(1) = "b100"
  Values(2) = CInt(30000)
  Names(2) = "i30000"
  Values(3) = CInt(-5)
  Names(3) = "i-5"
  Values(4) = CInt(0)
  Names(4) = "i0"
  Values(5) = CLng(2000000000)
  Names(5) = "l2e9"
  Values(6) = CLng(7)
  Names(6) = "l7"
  Values(7) = CDbl(2.5)
  Names(7) = "d2.5"
  Values(8) = CDbl(1E+308)
  Names(8) = "d1e308"
  For A = 0 To 8
    For B = 0 To 8
      Line = Names(A) & " " & Names(B) & ":"
      Err.Clear
      R = Empty
      R = Values(A) + Values(B)
      Line = Line & " " & Describe(R)
      R = Empty
      R = Values(A) - Values(B)
      Line = Line & " " & Describe(R)
      R = Empty
      R = Values(A) * Values(B)
      Line = Line & " " & Describe(R)
      R = Empty
      R = Values(A) / Values(B)
      Line = Line & " " & Describe(R)
      R = Empty
      R = (Values(A) = Values(B))
      Line = Line & " " & Describe(R)
      R = Empty
      R = (Values(A) <> Values(B))
      Line = Line & " " & Describe(R)
      R = Empty
      R = (Values(A) < Values(B))
      Line = Line & " " & Describe(R)
      R = Empty
      R = (Values(A) > Values(B))
      Line = Line & " " & Describe(R)
      R = Empty
      R = (Values(A) <= Values(B))
      Line = Line & " " & Describe(R)
      R = Empty
      R = (Values(A) >= Values(B))
      Line = Line & " " & Describe(R)
      Console.WriteLine Line
    Next B
  Next A
  For A = 0 To 6
    Err.Clear
    R = Empty
    R = Not Values(A)
    Line = Names(A) & " not: " & Describe(R)
    For B = 0 To 6
      R = Empty
      R = Values(A) And Values(B)
      Line = Line & " " & Describe(R)
      R = Empty
      R = Values(A) Or Values(B)
      Line = Line & " " & Describe(R)
      R = Empty
      R = Values(A) Xor Values(B)
      Line = Line & " " & Describe(R)
      R = Empty
      R = Values(A) Eqv Values(B)
      Line = Line & " " & Describe(R)
      R = Empty
      R = Values(A) Imp Values(B)
      Line = Line & " " & Describe(R)
    Next B
    Console.WriteLine Line
  Next A
  V = CInt(32767)
  R = V + 1
  Console.WriteLine "integer + typed 1: " & Describe(R)
  R = 1 + V
  Console.WriteLine "typed 1 + integer: " & Describe(R)
  R = V * 2.5
  Console.WriteLine "integer * typed 2.5: " & Describe(R)
  R = (V < 40000&)
  Console.WriteLine "integer < typed long: " & Describe(R)
  R = (32767 = V)
  Console.WriteLine "typed integer = integer: " & Describe(R)
  V = CByte(255)
  R = V - CByte(255)
  Console.WriteLine "byte - byte: " & Describe(R)

  Check = 0
  Ticks = GetTickCount()
  V = 0
  For I = 1 To 3000000
    V = V + 1
  Next I
  W = 0#
  For I = 1 To 3000000
    W = W * 0.5 + 1.5
  Next I
  For I = 1 To 3000000
    If (V > W) Then Check = (Check + 1)
  Next I
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 400) Then
    Console.WriteLine "fast: " & CStr(V) & " " & CStr(Check)
  Else
    Console.WriteLine "slow: " & CStr(V) & " " & CStr(Check) & " in " & CStr(Ticks) & " ms"
  End If
End Sub
