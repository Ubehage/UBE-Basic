' UCase, LCase, Trim, LTrim, RTrim and Space given a Variant (0.0.107), as VB6 (measured 2026-12-12): a
' Variant's text is used (True "TRUE"), Null gives Null without $ and error 94 with $, Empty gives "", the
' result is a Variant holding a String (VarType 8); Space of Null is error 94, of a String its number, of a
' String that is no number error 13. Fractions with a point (owner's rule). Err is kept.
Option Explicit
Private Sub Report(ByVal Title As String, ByVal V As Variant)
  If IsNull(V) Then
    Console.WriteLine Title & ": err=" & Err.Number & " VarType=" & VarType(V) & " [Null]"
  Else
    Console.WriteLine Title & ": err=" & Err.Number & " VarType=" & VarType(V) & " [" & V & "] len=" & Len(V)
  End If
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim V As Variant, W As Variant, S As String, A(1) As Variant
  On Error Resume Next
  V = "Ab": W = UCase(V): Report "UCase V", W
  V = "Ab": W = UCase$(V): Report "UCase$ V", W
  V = "Ab": W = LCase(V): Report "LCase V", W
  V = Null: W = UCase(V): Report "UCase Null", W
  V = Null: W = "kept": W = UCase$(V): Report "UCase$ Null", W
  V = Null: W = LCase(V): Report "LCase Null", W
  V = Null: W = "kept": W = LCase$(V): Report "LCase$ Null", W
  V = Null: W = Trim(V): Report "Trim Null", W
  V = Null: W = "kept": W = Trim$(V): Report "Trim$ Null", W
  V = Null: W = LTrim(V): Report "LTrim Null", W
  V = Null: W = RTrim(V): Report "RTrim Null", W
  V = Null: W = "kept": W = RTrim$(V): Report "RTrim$ Null", W
  V = Null: W = "kept": W = Space(V): Report "Space Null", W
  V = Null: W = "kept": W = Space$(V): Report "Space$ Null", W
  V = True: W = UCase(V): Report "UCase True", W
  V = True: W = LCase(V): Report "LCase True", W
  V = 1.5: W = UCase(V): Report "UCase 1.5", W
  V = Empty: W = UCase(V): Report "UCase Empty", W
  V = Empty: W = Trim(V): Report "Trim Empty", W
  V = Empty: W = Space(V): Report "Space Empty", W
  V = 12: W = Trim(V): Report "Trim 12", W
  V = "  x  ": W = Trim(V): Report "Trim V", W
  V = "  x  ": W = LTrim(V): Report "LTrim V", W
  V = "  x  ": W = RTrim(V): Report "RTrim V", W
  V = "  x  ": W = Trim$(V): Report "Trim$ V", W
  V = 3: W = Space(V): Report "Space V3", W
  V = "3": W = Space(V): Report "Space V""3""", W
  V = 2.5: W = Space(V): Report "Space V2.5", W
  V = 3.5: W = Space$(V): Report "Space$ V3.5", W
  V = -1: W = "kept": W = Space(V): Report "Space V-1", W
  V = "x": W = "kept": W = Space(V): Report "Space Vx", W
  A(1) = " e ": W = UCase(Trim(A(1))): Report "element", W
  V = "ab": S = UCase(V): Report "to a String", S
  V = Null: S = "kept": S = UCase(V): Report "Null to a String", S
  V = "ab": Report "inline", UCase(V) & LCase(V) & "|" & Trim(V) & Space(2)
  V = "q": Err.Number = 11: W = UCase(V): Report "Err kept", W
End Sub
