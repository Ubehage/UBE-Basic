Option Explicit
Sub Show(ByVal S As String)
  Console.WriteLine S
End Sub
Sub Main()
  Console.Show
  Dim F As Single, D As Double
  F = -2.5: D = -2.5
  Show CStr(Abs(F) / 3) & " " & CStr(Abs(D) / 3) & " " & CStr(Abs(Int(F)) / 7)
  Show CStr(Int(F) * 0.1!) & " " & CStr(Int(D) * 0.1!)
  Show CStr(Fix(F) * 0.1!) & " " & CStr(Fix(D) * 0.1!)
  Show CStr(Round(F) * 0.1!) & " " & CStr(Round(D) * 0.1!)
  Show CStr(Round(F, 1) / 7) & " " & CStr(Round(D, 1) / 7)
  Show CStr(Sgn(F) * 0.1!) & " " & CStr(Sgn(D) * 0.1!)
  Show CStr(CSng(D) / 7) & " " & CStr(CDbl(F) / 7)
  Show CStr(CSng(1) / 7) & " " & CStr(CDbl(1) / 7) & " " & CStr(CSng(D * 3) / 7)
  Show CStr(CInt(D) * 0.1!) & " " & CStr(CInt(F) * 0.1!)
  F = Int(F / 3): D = Fix(D / 3)
  Show F & " " & D
End Sub
