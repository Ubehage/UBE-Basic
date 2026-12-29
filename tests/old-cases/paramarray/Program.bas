' ParamArray (0.0.105), as VB6 (measured 2026-12-11 and 2026-12-12): the arguments left become an array of
' Variants from 0, also under Option Base 1; none gives LBound 0, UBound -1; each element keeps its argument's
' type; one left out between commas is missing (VarType 10, IsMissing). The callee only reads the elements here.
Option Explicit
Option Base 1
Private Function Total(ParamArray Values() As Variant) As Variant
  Dim I As Long, T As Variant
  T = 0
  For I = LBound(Values) To UBound(Values)
    T = T + Values(I)
  Next I
  Total = T
End Function
Private Sub Show(ByVal Title As String, ParamArray Args())
  Dim I As Long, S As String
  S = Title & ": " & LBound(Args) & " to " & UBound(Args) & " ["
  For I = LBound(Args) To UBound(Args)
    If IsMissing(Args(I)) Then
      S = S & " missing"
    Else
      S = S & " " & TypeName(Args(I)) & "=" & Args(I)
    End If
  Next I
  Console.WriteLine S & " ]"
End Sub
Private Function Count(ParamArray A()) As Long
  Count = (UBound(A) - LBound(A)) + 1
End Function
Private Function Join2(ByVal Separator As String, ParamArray Parts()) As String
  Dim I As Long
  For I = 0 To UBound(Parts)
    If I > 0 Then Join2 = Join2 & Separator
    Join2 = Join2 & Parts(I)
  Next I
End Function
Private Function Deep(ByVal N As Long, ParamArray Extra()) As Long
  If N = 0 Then
    Deep = UBound(Extra) + 1
  Else
    Deep = Deep(N - 1, N, N, N) + UBound(Extra) + 1
  End If
End Function
Private Sub Takes(ByVal V As Variant, ByVal L As Long, ByRef W As Variant, ByVal S As String)
  Console.WriteLine "Takes: " & V & " " & L & " " & W & " " & S
End Sub
Private Sub PassOn(ParamArray P())
  Dim B() As Variant
  Takes P(0), P(1), (P(2)), P(3)
  B = P
  Console.WriteLine "copy: " & LBound(B) & " to " & UBound(B) & " " & B(0)
End Sub
Sub Main()
  Console.Show
  Dim X As Variant, L As Long, S As String, I As Long, B As Byte, C As Currency, D As Double, G As Single, N As Integer
  Show "none"
  Show "three", 1, "two", 3.5
  Show "kinds", True, Null, Empty, 2147483647, 32768, -32768
  B = 200: C = 1.5: D = 0.25: G = 0.5
  N = 7
  Show "typed", B, C, D, G, N
  Show "skip", 1, , 3
  Show "gaps", , , 4
  X = "x": L = 41: S = "s"
  Show "vars", X, L, S, S & "t", L + 1, (X)
  Console.WriteLine "after: " & X & " " & L & " " & S
  Console.WriteLine "Total " & Total(1, 2.5, "3") & " " & Total() & " " & Total & " " & TypeName(Total(1, 2))
  Console.WriteLine "Count " & Count() & " " & Count(1) & " " & Count(1, 2, 3, 4, 5, 6, 7, 8, 9, 10)
  For I = 1 To 3
    Console.WriteLine Join2("-", "a" & I, I, String$(I, "z"))
  Next I
  Console.WriteLine "Deep " & Deep(4)
  PassOn 1.5, "22", X, 9
End Sub
