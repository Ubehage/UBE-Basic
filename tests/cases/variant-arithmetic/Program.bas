' Arithmetic with Variants (0.0.97), as VB6 works it out (measured 2026-12-11): the result's type, widening
' on overflow (Integer to Long; Long to LongLong and LongLong to Double in UBE, where VB6 goes from Long to a
' Double), + of Strings joins, a String with a number is a Double, Empty is 0, Null gives Null, errors 13, 6
' (also 5 / 0 with Variants) and 11 (5 \ 0); the target keeps its value after an error.
Option Explicit
Sub Show(ByVal Title As String, V As Variant)
  If IsNull(V) Then
    Console.WriteLine Title & " | " & TypeName(V) & " | err=" & Err.Number
  Else
    Console.WriteLine Title & " | " & TypeName(V) & " [" & V & "] err=" & Err.Number
  End If
  Err.Clear
End Sub
Sub Main()
  On Error Resume Next
  Console.Show
  Dim A, B, R
  Dim I As Integer
  Dim S As String
  Dim T As Date
  A = 1: B = 2: R = A + B: Show "Int 1 + Int 2", R
  A = 32767: B = 1: R = A + B: Show "Int 32767 + 1", R
  A = 32767: R = A - B: Show "Int 32767 - 1", R
  A = -32768: R = A - B: Show "Int -32768 - 1", R
  A = 2147483647: R = A + B: Show "Long max + 1", R
  Dim By As Byte
  By = 255: A = By: By = 1: B = By: R = A + B: Show "Byte 255 + Byte 1", R
  By = 2: A = By: By = 3: B = By: R = A + B: Show "Byte 2 + Byte 3", R
  R = A - B: Show "Byte 2 - Byte 3", R
  A = 200: B = 200: R = A * B: Show "200 * 200", R
  A = 100000: B = 100000: R = A * B: Show "100000 * 100000", R
  A = 7: B = 2: R = A / B: Show "7 / 2", R
  R = A \ B: Show "7 \ 2", R
  R = A Mod B: Show "7 Mod 2", R
  A = 2: B = 3: R = A ^ B: Show "2 ^ 3", R
  A = 1.5!: B = 1: R = A + B: Show "Single 1.5 + Int 1", R
  B = 40000: R = A + B: Show "Single 1.5 + Long", R
  A = "1": B = "2": R = A + B: Show "Str 1 + Str 2", R
  B = 2: R = A + B: Show "Str 1 + Int 2", R
  A = "a": R = 5: R = A + B: Show "Str a + 2", R
  A = 1.5: B = "2": R = A + B: Show "Dbl 1.5 + Str 2", R
  A = "3": B = "2": R = A - B: Show "Str 3 - Str 2", R
  R = A * B: Show "Str 3 * Str 2", R
  A = #2030-01-02#: B = 1: R = A + B: Show "Date + 1", R
  B = 1.5: R = A + B: Show "Date + 1.5", R
  B = #2030-01-01#: R = A - B: Show "Date - Date", R
  A = 2.5@: B = 1: R = A + B: Show "Cur 2.5 + Int 1", R
  B = 1.5: R = A + B: Show "Cur 2.5 + Dbl 1.5", R
  A = True: B = True: R = A + B: Show "True + True", R
  By = 1: B = By: R = A + B: Show "True + Byte 1", R
  A = 1: R = -A: Show "-Int 1", R
  A = -32768: R = -A: Show "-Int -32768", R
  A = "5": R = -A: Show "-Str 5", R
  A = True: R = -A: Show "-True", R
  R = Empty
  A = Empty: R = A + 1: Show "Empty + 1", R
  R = A + 1.5: Show "Empty + 1.5", R
  R = A + A: Show "Empty + Empty", R
  R = A + "a": Show "Empty + Str a", R
  A = Null: R = A + 1: Show "Null + 1", R
  R = A * 0: Show "Null * 0", R
  R = "x" + A: Show "Str x + Null", R
  I = 5: A = "1": R = I + A: Show "Integer var 5 + V(Str 1)", R
  S = "1": A = "2": R = S + A: Show "String var 1 + V(Str 2)", R
  A = 2: R = S + A: Show "String var 1 + V(Int 2)", R
  A = True: R = A + 1.5: Show "True + Dbl 1.5", R
  A = 1E+308: R = A * A: Show "1E308 * 1E308", R
  A = 5: B = 0: R = A / B: Show "5 / 0", R
  R = A \ B: Show "5 \ 0", R
  A = 2.5: R = A \ 1: Show "2.5 \ 1", R
  A = 3.4E+38!: R = A * A: Show "Single max * Single max", R
  A = 922337203685477@: R = A * A: Show "Cur big * Cur big", R
  Dim Q As LongLong: Q = 9223372036854775807: A = Q: R = A + 1: Show "LongLong max + 1", R
  A = 3: I = A * 2 + 1: Console.WriteLine "I = A * 2 + 1: " & I
  Console.WriteLine "Print: " & (A + 0.5)
  If A - 3 Then Console.WriteLine "wrong" Else Console.WriteLine "A - 3 is False"
  Console.WriteLine Len(A * 1000)
End Sub
