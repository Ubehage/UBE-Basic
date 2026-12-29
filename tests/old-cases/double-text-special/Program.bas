Option Explicit
Sub Show(ByVal Label As String, ByVal High As Long, ByVal Low As Long)
  Dim D As Double
  PokeLong VarPtr(D), Low
  PokeLong VarPtr(D) + 4, High
  Console.WriteLine Label & "|" & CStr(D) & "|"
End Sub
Sub ShowS(ByVal Label As String, ByVal Bits As Long)
  Dim F As Single
  PokeLong VarPtr(F), Bits
  Console.WriteLine "S " & Label & "|" & CStr(F) & "|"
End Sub
Sub Main()
  Console.Show
  Show "inf", &H7FF00000, 0
  Show "-inf", &HFFF00000, 0
  Show "qnan", &H7FF80000, 0
  Show "-qnan", &HFFF80000, 0
  Show "snan", &H7FF00000, 1
  Show "-snan", &HFFF00000, 1
  Show "negzero", &H80000000, 0
  ShowS "inf", &H7F800000
  ShowS "-inf", &HFF800000
  ShowS "qnan", &H7FC00000
  ShowS "-qnan", &HFFC00000
End Sub
