Function Main() As Long
  Dim I As Long
  Dim V As Variant
  Dim Total As Double
  For I = 1 To 1000000
    V = CStr(I) & ".5"
    Randomize V
    Total = Total + Rnd
  Next I
  If (Total > 0) Then Main = 1
End Function
