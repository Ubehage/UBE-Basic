Attribute VB_Name = "Program"
'Text comparison on a text of a million characters: InStr, InStrRev, Replace, Split and StrComp with
'vbTextCompare, 20 rounds each, take under 1.1 s (VB6: 1.09 s, measured 2026-12-22), and the binary InStr beside
'them stays under 0.05 s (VB6: 0.015 s).
Option Explicit

Sub Main()
  Dim Text As String
  Dim Other As String
  Dim I As Long
  Dim Total As Double
  Dim T As Double
  Dim P() As String
  Console.Show
  Text = String$(1000000, "a")
  Mid$(Text, 500000, 3) = "xYz"
  Mid$(Text, 999990, 5) = "Stra" & ChrW$(223)
  Other = UCase$(Text)
  T = Timer
  For I = 1 To 20
    Total = Total + InStr(1, Text, "XyZ", vbTextCompare) + InStr(1, Text, "STRASS", vbTextCompare)
    Total = Total + InStrRev(Text, "xyz", -1, vbTextCompare)
    Total = Total + Len(Replace(Text, "XYZ", "#", 1, -1, vbTextCompare))
    P = Split(Text, "XYZ", -1, vbTextCompare)
    Total = Total + UBound(P)
    Total = Total + StrComp(Text, Other, vbTextCompare)
  Next I
  T = (Timer - T)
  If (T < 1.1) Then Console.WriteLine "text fast " & CStr(Total) Else Console.WriteLine "text slow " & CStr(Total) & " " & Format$(T, "0.000") & " s"
  Total = 0
  T = Timer
  For I = 1 To 20
    Total = Total + InStr(1, Text, "xYz") + InStr(1, Text, "Stra" & ChrW$(223))
  Next I
  T = (Timer - T)
  If (T < 0.05) Then Console.WriteLine "binary fast " & CStr(Total) Else Console.WriteLine "binary slow " & CStr(Total) & " " & Format$(T, "0.000") & " s"
End Sub
