Attribute VB_Name = "Program"
'StrComp with a text comparison spells out Windows' expansions for the locale: a ligature or a squared unit is the same
'as its letters. Each line: the pair, then StrComp by 1 (the user's regional settings, Danish where the output was
'measured), &H409 English, &H406 Danish, &H407 German and &H40F Icelandic.
Option Explicit

Private Sub Pair(ByVal A As String, ByVal B As String)
  Console.WriteLine A & " | " & B & ": " & R(U(A), U(B), 1) & " " & R(U(A), U(B), &H409) & " " & R(U(A), U(B), &H406) & " " & R(U(A), U(B), &H407) & " " & R(U(A), U(B), &H40F)
End Sub

Private Function R(ByVal A As String, ByVal B As String, ByVal Compare As Long) As String
  On Error GoTo Failed
  R = CStr(StrComp(A, B, Compare))
  Exit Function
Failed:
  R = "error " & CStr(Err.Number)
End Function

Sub Main()
  Console.Show
  Pair "\u00DF", "ss"
  Pair "\u00DF", "sz"
  Pair "Stra\u00DFe", "STRASSE"
  Pair "\u00E6", "ae"
  Pair "\u00C6rlig", "aerlig"
  Pair "\u0153", "oe"
  Pair "\u0152uvre", "oeuvre"
  Pair "\u00FE", "th"
  Pair "\uFB01", "fi"
  Pair "\uFB01x", "FIX"
  Pair "\u0133", "ij"
  Pair "\u01C9", "lj"
  Pair "\u338F", "kg"
  Pair "\u00DF\u00DF", "ssss"
  Pair "a\u00DFb", "assc"
End Sub

'Text from a pattern: \uXXXX is the character of that code.
Private Function U(ByVal S As String) As String
  Dim I As Long
  Dim T As String
  I = 1
  Do While (I <= Len(S))
    If (Mid$(S, I, 2) = "\u") Then
      T = T & ChrW$(CLng("&H" & Mid$(S, I + 2, 4)))
      I = (I + 6)
    Else
      T = T & Mid$(S, I, 1)
      I = (I + 1)
    End If
  Loop
  U = T
End Function
