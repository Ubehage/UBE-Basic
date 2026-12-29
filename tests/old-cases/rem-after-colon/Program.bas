' Rem after a colon starts a comment to the end of the line (0.0.110), as at the start of a line and as in
' VB6 (measured 2026-12-12): what follows it, a colon and a statement too, is part of the comment; without a
' space (X = 1:Rem), in a one-line If, and a comment that ends in " _" goes on in the next line.
Option Explicit
Sub Main()
  Console.Show
  Dim X As Long
  X = 1: Rem a note
  Console.WriteLine "after a note: " & X
  X = 2: Rem the rest is a comment: X = 3
  Console.WriteLine "rest of the line: " & X
  X = 4:Rem no space
  Console.WriteLine "no space: " & X
  If X = 4 Then X = 5: Rem in a one-line If
  Console.WriteLine "one-line If: " & X
  X = 6: REM capitals _
  X = 7
  Console.WriteLine "continued: " & X
  X = 8: Rem
  Console.WriteLine "empty Rem: " & X
End Sub
