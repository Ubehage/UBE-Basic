' Trim$, LTrim$ and RTrim$ next to each of the 65536 UTF-16 units (0.0.107): the lines are those of a VB6
' program that did the same (measured 2026-12-12): only U+0020 and U+3000 are removed.
Option Explicit
Sub Main()
  Console.Show
  Dim I As Long, S As String
  For I = 0 To 65535
    S = Trim$(ChrW$(I) & "a" & ChrW$(I))
    If S <> ChrW$(I) & "a" & ChrW$(I) Then Console.WriteLine "T " & Hex$(I) & " len=" & Len(S)
    S = LTrim(ChrW$(I) & "a")
    If S <> ChrW$(I) & "a" Then Console.WriteLine "LT " & Hex$(I)
    S = RTrim$("a" & ChrW$(I))
    If S <> "a" & ChrW$(I) Then Console.WriteLine "RT " & Hex$(I)
  Next
End Sub
