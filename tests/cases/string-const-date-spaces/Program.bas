' Text read as a date in constants, with 4194304 spaces after it (B16): a Date constant, and text added to a Date.
Option Explicit
Const B0 = "                                                                "
Const B1 = B0 & B0
Const B2 = B1 & B1
Const B3 = B2 & B2
Const B4 = B3 & B3
Const B5 = B4 & B4
Const B6 = B5 & B5
Const B7 = B6 & B6
Const B8 = B7 & B7
Const B9 = B8 & B8
Const B10 = B9 & B9
Const B11 = B10 & B10
Const B12 = B11 & B11
Const B13 = B12 & B12
Const B14 = B13 & B13
Const B15 = B14 & B14
Const B16 = B15 & B15
Const D As Date = "2000-01-02" & B16
Const E = ("2000-01-04 12:00" & B16) + #12/31/1899#

Function Main() As Long
  Main = ((CLng(D) - 36525) + (10 * Int(E - D)))
End Function
