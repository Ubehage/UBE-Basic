' UCase, LCase, Trim, LTrim, RTrim and Space (0.0.107) as VB6 (measured 2026-12-12): with and without $, the
' empty String, only spaces, tabs kept, ideographic spaces removed, Space rounding half to even, a negative
' count error 5; a String result used at once, in an expression, and as an argument.
Option Explicit
Private Sub Show(ByVal Title As String, ByVal S As String)
  Console.WriteLine Title & ": err=" & Err.Number & " [" & S & "] len=" & Len(S)
  Err.Clear
End Sub

Private Function Twice(ByVal S As String) As String
  Twice = S & S
End Function

Sub Main()
  Console.Show
  Dim S As String, T As String, N As Long, D As Double, A(1) As String
  On Error Resume Next
  S = "Hello, World 123"
  Show "UCase", UCase(S)
  Show "UCase$", UCase$(S)
  Show "LCase", LCase(S)
  Show "LCase$", LCase$(S)
  Show "UCase empty", UCase("")
  Show "LCase empty", LCase$("")
  Show "Latin-1", "" & AscW(UCase(ChrW$(230))) & " " & AscW(UCase$(ChrW$(248))) & " " & AscW(LCase(ChrW$(198))) & " " & AscW(LCase$(ChrW$(216)))
  Show "UCase sharp s", Len(UCase(ChrW$(223))) & "|" & AscW(UCase(ChrW$(223)))
  Show "UCase y diaeresis", "" & AscW(UCase$(ChrW$(255)))
  Show "LCase I dot", "" & AscW(LCase(ChrW$(304)))
  Show "UCase greek", "" & AscW(UCase(ChrW$(945))) & " " & AscW(LCase(ChrW$(913)))
  Show "UCase cyrillic", "" & AscW(UCase(ChrW$(1078))) & " " & AscW(LCase(ChrW$(1046)))
  S = "  a b  "
  Show "Trim", Trim(S)
  Show "Trim$", Trim$(S)
  Show "LTrim", LTrim(S)
  Show "LTrim$", LTrim$(S)
  Show "RTrim", RTrim(S)
  Show "RTrim$", RTrim$(S)
  Show "Trim empty", Trim("")
  Show "Trim spaces", Trim$("     ")
  Show "LTrim spaces", LTrim("   ")
  Show "RTrim spaces", RTrim$("   ")
  Show "Trim tab", "" & Len(Trim(vbTab & " x " & vbTab))
  Show "Trim ideographic", "" & Len(Trim$(ChrW$(12288) & "x" & ChrW$(12288)))
  Show "Space 0", Space(0)
  Show "Space 3", Space(3)
  Show "Space$ 3", Space$(3)
  N = 5
  Show "Space N", Space$(N) & "|"
  D = 2.5
  Show "Space 2.5", Space(D)
  D = 3.5
  Show "Space 3.5", Space$(D)
  S = "kept": S = Space(-1)
  Show "Space -1", S
  N = -2: S = "kept": S = Space$(N)
  Show "Space -2", S
  Show "inline", UCase(Trim("  ab ")) & LCase(Space(1) & "CD")
  Show "argument", Twice(UCase$("x"))
  A(0) = " q ": A(1) = UCase(Trim$(A(0)))
  Show "element", A(1)
  Err.Number = 11: S = UCase("u"): Show "Err kept", S
End Sub
