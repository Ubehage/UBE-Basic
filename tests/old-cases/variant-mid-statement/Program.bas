' Variants in the Mid statement (0.0.100), as VB6 (measured 2026-12-11): the start and length are read as
' numbers ("2" is 2, 2.5 rounds to 2, Null is error 94, Empty and True are error 5), the value as text.
Option Explicit
Private Sub T(ByVal Title As String, V As Variant, ByVal Which As Long)
  Dim S As String
  On Error Resume Next
  S = "abcdef"
  Err.Clear
  Select Case Which
    Case 1: Mid$(S, V) = "XY"
    Case 2: Mid$(S, 2, V) = "XYZ"
    Case 3: Mid$(S, 2) = V
    Case 4: Mid(S, V, V) = "XYZ"
  End Select
  Console.WriteLine Title & ": " & S & " err=" & Err.Number
End Sub
Sub Main()
  Console.Show
  Dim V As Variant
  Dim I As Integer
  V = "2": T "start Str 2", V, 1
  V = 2.6: T "start Dbl 2.6", V, 1
  V = 2.5: T "start Dbl 2.5", V, 1
  V = Null: T "start Null", V, 1
  V = Empty: T "start Empty", V, 1
  V = "x": T "start Str x", V, 1
  V = True: T "start True", V, 1
  V = 2: T "length 2", V, 2
  V = Null: T "length Null", V, 2
  V = "1": T "length Str 1", V, 2
  I = 57: V = I: T "value Int 57", V, 3
  V = Null: T "value Null", V, 3
  V = Empty: T "value Empty", V, 3
  V = True: T "value True", V, 3
  V = 3: T "start and length 3", V, 4
End Sub
