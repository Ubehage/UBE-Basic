Attribute VB_Name = "Program"
Option Explicit

'Writes a result with its type and the error, then clears it.
Private Sub W(ByVal Name As String, ByVal R As Variant)
  Console.WriteLine Name & " = [" & CStr(R) & "] " & TypeName(R) & " err " & Err.Number
  Err.Clear
End Sub

'A number, Boolean or Date where a string function takes a String becomes its text.
Sub Main()
  Dim R As Variant, S As String, V As Variant, L As Long, D As Double
  Console.Show
  On Error Resume Next
  R = "-": R = Left$(12345, 2): W "left number", R
  R = "-": R = Left$(1.5, 2): W "left 1.5", R
  R = "-": R = Left$(True, 2): W "left true", R
  R = "-": R = Left$(#1/2/2000#, 4): W "left date", R
  R = "-": R = Mid$(123456, 2, 3): W "mid number", R
  R = "-": R = InStr(12345, 3): W "instr number", R
  R = "-": R = InStr(1, 12345, 3): W "instr 1 number", R
  R = "-": R = InStrRev(12345, 3): W "instrrev number", R
  R = "-": R = UCase$(5): W "ucase number", R
  R = "-": R = LCase$(True): W "lcase true", R
  R = "-": R = Replace(12321, 2, 9): W "replace number", R
  R = "-": R = Trim$(12): W "trim number", R
  R = "-": R = StrReverse(123): W "strreverse number", R
  R = "-": R = Asc(65): W "asc number", R
  R = "-": R = AscW(65): W "ascw number", R
  R = "-": R = StrComp(12, 12): W "strcomp number", R
  V = 12345
  R = "-": R = Left$(V, "2"): W "left variant", R
  R = "-": R = AscW(Mid$(12345, 2, 1)): W "ascw mid number", R
  L = -45: D = 0.1
  R = "-": R = Right$(L, 2) & Left$(D, 3) & Len(Trim$(L)): W "variables", R
  R = "-": R = Left$(1@ / 3@, 6): W "currency", R
  R = "-": R = Mid$(1 / 3, 1, 5) & "|" & Left$(1 / 0, 1): W "fails", R
  S = "abcdef"
  Mid$(S, 2, 1) = ChrW$("90")
  W "mid statement chrw text", S
End Sub
