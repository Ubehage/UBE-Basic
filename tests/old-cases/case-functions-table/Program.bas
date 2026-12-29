' UCase$ and LCase$ of each of the 65536 UTF-16 units (0.0.107): the lines are those of a VB6 program that
' did the same (measured 2026-12-12): every unit that changes, its upper and its lower case, and their lengths.
Option Explicit
Sub Main()
  Console.Show
  Dim I As Long, U As Long, L As Long, S As String, N As Long
  For I = 0 To 65535
    S = UCase$(ChrW$(I)): U = AscW(S): N = Len(S)
    S = LCase(ChrW$(I)): L = AscW(S)
    If (U <> I) Or (L <> I) Or (N <> 1) Or (Len(S) <> 1) Then Console.WriteLine "C " & Hex$(I) & " " & Hex$(U) & " " & Hex$(L) & " " & N & " " & Len(S)
  Next
End Sub
