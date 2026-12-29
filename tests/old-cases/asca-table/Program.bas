' AscA of all 65536 UTF-16 units and ChrA of 0 to 255 (0.0.137): Windows-1252 on every PC, the closest
' character where it has none (output.txt is VB6's Asc and Chr on a PC with code page 1252, measured 2026-12-13).
Option Explicit
Sub Main()
  Dim U As Long
  Dim A As Long
  Console.Show
  For U = 0 To 65535
    A = AscA(ChrW(U))
    If ((A <> 63) Or (U = 63)) Then Console.WriteLine U & " " & A
  Next U
  For U = 0 To 255
    Console.WriteLine "chr " & U & " " & AscW(ChrA(U))
  Next U
End Sub
