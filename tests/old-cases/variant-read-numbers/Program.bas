' Variants read as whole numbers (0.0.101), as VB6 (measured 2026-12-11): ReDim's bounds ("3" 3, 2.5 2,
' 3.5 4, Null 94, "x" 13), UBound's dimension, Err.Raise's number (5.5 6, True -1, Empty 0 so 5), and the
' address and value of UBE's Peek and Poke (the value as the type written: 300 in a Byte is error 6).
Option Explicit
Private Sub R(ByVal Title As String, V As Variant)
  Dim A() As Long
  On Error Resume Next
  ReDim A(0)
  Err.Clear
  ReDim A(V)
  Console.WriteLine "ReDim A(" & Title & "): UBound=" & UBound(A) & " err=" & Err.Number
  Err.Clear
  ReDim A(1 To V)
  Console.WriteLine "ReDim A(1 To " & Title & "): UBound=" & UBound(A) & " err=" & Err.Number
End Sub
Private Sub U(ByVal Title As String, V As Variant)
  Dim A(1 To 3, 4 To 9) As Long
  Dim L As Long
  On Error Resume Next
  L = -7
  Err.Clear
  L = UBound(A, V)
  Console.WriteLine "UBound(A, " & Title & ")=" & L & " err=" & Err.Number
End Sub
Private Sub Raise(V As Variant)
  Err.Raise V
End Sub
Private Sub E(ByVal Title As String, V As Variant)
  On Error Resume Next
  Err.Clear
  Raise V
  Console.WriteLine "Err.Raise " & Title & ": err=" & Err.Number
End Sub
Private Sub P(ByVal Title As String, V As Variant)
  Dim B As Byte
  Dim L As Long
  Dim Address As Variant
  On Error Resume Next
  B = 1
  L = 1
  Err.Clear
  Address = VarPtr(B)
  PokeByte Address, V
  Address = VarPtr(L)
  PokeLong Address, V
  Console.WriteLine "Poke " & Title & ": B=" & B & " L=" & L & " PeekLong=" & PeekLong(Address) & " err=" & Err.Number
End Sub
Sub Main()
  Console.Show
  Dim V As Variant
  V = "3": R "Str 3", V
  V = 2.5: R "Dbl 2.5", V
  V = 3.5: R "Dbl 3.5", V
  V = Null: R "Null", V
  V = "x": R "Str x", V
  V = "2": U "Str 2", V
  V = 1.5: U "Dbl 1.5", V
  V = Null: U "Null", V
  V = 3: U "3", V
  V = "1000": E "Str 1000", V
  V = 5.5: E "Dbl 5.5", V
  V = Null: E "Null", V
  V = Empty: E "Empty", V
  V = "x": E "Str x", V
  V = True: E "True", V
  V = "200": P "Str 200", V
  V = 300: P "300", V
  V = Null: P "Null", V
End Sub
