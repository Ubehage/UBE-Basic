' Print # in every form: zones, Tab, Spc, ; and , at the end, two items side by side, an empty Print #, and
' each kind of value. VB6 wrote the same bytes (measured 2026-12-15) except where it follows the PC's regional
' settings (1,5 and 29-02-2024 here); UBE writes 1.5 and 2024-02-29 (owner, 2026-12-15).
Option Explicit
Sub Main()
  Dim D As Date
  Dim C As Currency
  Dim B As Byte
  Dim Sg As Single
  Dim Db As Double
  Dim I As Integer
  Dim L As Long
  Dim Bo As Boolean
  Dim V As Variant
  Dim N As Variant
  Dim S As String
  Open "forms.txt" For Output As #1
  Print #1, "1234567890123456", "x"
  Print #1, "12345678901234", "y"
  Print #1, , "second zone"
  Print #1, "a"; "b"; "c"
  Print #1, "a", "b", "c", "d", "e", "f", "g"
  Print #1,
  Print #1,
  Print #1, "trail";
  Print #1, " semicolon"
  Print #1, "comma",
  Print #1, "after"
  Print #1, "c" "d"
  Print #1, Tab; "t"; Tab; "u"
  Print #1, "abcdef"; Tab(3); "z"; Tab(3); "w"; Tab(10); "v"
  Print #1, Tab(0); "t0"; Tab(-5); "tm"
  Print #1, Spc(-2); "s"; Spc(0); "t"; Spc(3); "u"
  B = 200
  I = -5
  L = 123456789
  Bo = True
  N = Null
  S = ""
  Print #1, B; I; L; 0; -7; Bo; False; V; N; S; "|"
  Print #1, B, I, L
  Sg = 1.5
  Db = -0.25
  C = 12.25
  Print #1, Sg; Db; 1E+20; 123456789012#; C
  D = DateSerial(2024, 2, 29) + TimeSerial(13, 5, 7)
  Print #1, D; "|"
  V = 42
  Print #1, V; "|"
  V = "text"
  Print #1, V; "|"
  Print #1, "last"
  Close #1
End Sub
