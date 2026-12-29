' Print # writes UTF-8 (owner, 2026-12-15; T33 part 1): a character outside the 16-bit range (a surrogate pair)
' as four bytes, a surrogate without its other half as U+FFFD (EF BF BD), NUL as a byte 0; a pair across the
' edge of the 4096-character pieces the library writes in, and a lone half at the very end; the edges of the
' one-, two-, three-byte forms. Append adds after the end; a file left open is written when the program ends
' (VB6). The expected files were made byte for byte by hand.
Option Explicit
Sub Main()
  Open "w.txt" For Output As #1
  Print #1, ChrW$(&HE6) & ChrW$(&H20AC)
  Print #1, ChrW$(&HD83D) & ChrW$(&HDE00)
  Print #1, "a" & ChrW$(&HD83D) & "b"
  Print #1, "a" & ChrW$(&HDE00) & "b"
  Print #1, "a" & ChrW$(0) & "b"
  Print #1, String$(4095, "x") & ChrW$(&HD83D) & ChrW$(&HDE00) & "y"
  Print #1, String$(4095, "x") & ChrW$(&HD83D)
  Print #1, ChrW$(&H7F) & ChrW$(&H80) & ChrW$(&H7FF) & ChrW$(&H800) & ChrW$(&HFFFF)
  Close
  Open "a.txt" For Output As 2
  Print #2, "one"
  Close 2
  Open "a.txt" For Append As 2
  Print #2, "two";
  Close 2
  Open "a.txt" For Append As 2
  Print #2, "three"
  Close 2
  Open "left.txt" For Output As 3
  Print #3, "left open"
End Sub
