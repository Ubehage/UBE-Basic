' Comparisons and Not, And, Or with Variants, and & of two Variants (0.0.98), as VB6 (measured 2026-12-11): a
' String and a number compare as text when the String is typed, as numbers when the number is typed and the
' String reads as one, else the number is smaller; Empty is "" or 0; Null gives Null (False as a condition),
' but Null And False is False and Null Or True True; Null & Null is Null.
Option Explicit
Sub Show(ByVal Title As String, V As Variant)
  If IsNull(V) Then
    Console.WriteLine Title & " | Null | err=" & Err.Number
  Else
    Console.WriteLine Title & " | " & TypeName(V) & " [" & V & "] err=" & Err.Number
  End If
  Err.Clear
End Sub
Sub Main()
  Console.Show
  Dim A, B, R, N, U
  Dim S As String
  Dim L As Long
  N = Null
  A = "10": B = "9": R = A < B: Show "Str 10 < Str 9", R
  A = 10: R = A < B: Show "Int 10 < Str 9 (Variants)", R
  R = A > B: Show "Int 10 > Str 9 (Variants)", R
  B = "abc": R = A < B: Show "Int 10 < Str abc (Variants)", R
  B = "10": R = A = B: Show "Int 10 = Str 10 (Variants)", R
  R = A < "9": Show "V(10) < literal 9", R
  R = A = "10": Show "V(10) = literal 10", R
  R = A < "abc": Show "V(10) < literal abc", R
  R = A > "9": Show "V(10) > literal 9", R
  R = A < "1": Show "V(10) < literal 1", R
  R = A > "1": Show "V(10) > literal 1", R
  B = "9": R = 10 < B: Show "literal 10 < V(Str 9)", R
  L = 10: R = L < B: Show "Long 10 < V(Str 9)", R
  R = L > B: Show "Long 10 > V(Str 9)", R
  B = "abc": R = L < B: Show "Long 10 < V(Str abc)", R
  R = 10 = B: Show "literal 10 = V(Str abc)", R
  B = "10": R = 10 = B: Show "literal 10 = V(Str 10)", R
  S = "9": A = "10": R = A < S: Show "V(Str 10) < String 9", R
  A = 10: S = "1": R = A < S: Show "V(10) < String 1", R
  R = A > S: Show "V(10) > String 1", R
  A = 10: B = 9: R = A < B: Show "Int 10 < Int 9", R
  B = 9.5: R = A < B: Show "Int 10 < Dbl 9.5", R
  A = "abc": B = "ABC": R = A = B: Show "abc = ABC", R
  R = U < "": Show "Empty < Str empty", R
  R = U < 1: Show "Empty < 1", R
  B = "a": R = U < B: Show "V(Empty) < V(Str a)", R
  R = N = N: Show "Null = Null", R
  R = 1 < N: Show "1 < Null", R
  R = N And False: Show "Null And False", R
  R = N And True: Show "Null And True", R
  R = N Or True: Show "Null Or True", R
  R = N Or False: Show "Null Or False", R
  R = Not N: Show "Not Null", R
  R = N & N: Show "Null & Null", R
  R = N & "x": Show "Null & x", R
  A = True: B = True: R = A And B: Show "True And True", R
  A = 12: B = 10: R = A And B: Show "Int 12 And Int 10", R
  Dim By As Byte
  By = 5: A = By: R = Not A: Show "Not Byte 5", R
  R = Not U: Show "Not Empty", R
  A = 5: If A > 3 Then Console.WriteLine "5 > 3 as a condition"
  If N = 1 Then Console.WriteLine "wrong" Else Console.WriteLine "Null = 1 is not True"
  If Not N Then Console.WriteLine "wrong" Else Console.WriteLine "Not Null is not True"
  A = 1: B = 2
  If (A < B) And (B < 3) Then Console.WriteLine "chain ok"
End Sub
