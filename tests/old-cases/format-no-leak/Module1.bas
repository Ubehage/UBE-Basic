Attribute VB_Name = "Module1"
Option Explicit

Private Function Count(ByVal N As Long) As Long
  Dim V As Variant
  Dim D As Date
  Dim Total As Long

  On Error Resume Next
  D = DateSerial(2000, 1, 1) + (N Mod 9000) + ((N Mod 86400) / 86400)
  Total = Len(Format$(N * 1.25, "#,##0.00;(#,##0.00);\z\e\r\o"))
  Total = Total + Len(Format$(D, "dddd d. mmmm yyyy hh:nn:ss AM/PM ww"))
  Total = Total + Len(Format$(CStr(N) & "abc", "!@@@@@@<"))
  Total = Total + Len(Format(N / 7, "0.000E+00%"))
  V = Null
  Total = Total + Len(Format(1, V)) + Err.Number
  Err.Clear
  Count = Total
End Function

Function Main() As Long
  Dim N As Long
  Dim Total As Long
  Dim Started As Single

  Started = Timer
  For N = 1 To 100000
    Total = Total + Count(N)
  Next N
  If (Total = 6188426) Then Main = 1
  If ((Timer - Started) > 15) Then Main = 2
End Function
