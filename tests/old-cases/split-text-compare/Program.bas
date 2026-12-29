Attribute VB_Name = "Program"
'Split with its fourth argument, how to compare: 1 (vbTextCompare) by the user's regional settings (Danish on the
'PC where VB6 was measured), another value as that locale. Case is ignored and the pieces keep their own case;
'ligatures are spelled out (U+00DF as "ss"), and a match that starts or ends inside a spelled-out ligature is
'skipped; Limit as in a binary Split.
Option Explicit

Private Function Pieces(ByVal A As String, ByVal B As String, ByVal Limit As Long, ByVal Compare As Long) As String
  On Error GoTo Failed
  Dim P() As String
  Dim I As Long
  Dim R As String
  P = Split(U(A), U(B), Limit, Compare)
  R = CStr(UBound(P)) & ":"
  For I = 0 To UBound(P)
    R = R & "[" & E(P(I)) & "]"
  Next I
  Pieces = R
  Exit Function
Failed:
  Pieces = "error " & CStr(Err.Number)
End Function

Sub Main()
  Dim S As Long
  Dim R As String
  Dim C As Long
  Dim V As Variant
  Console.Show
  R = ""
  For S = -1 To 4
    R = R & " " & Pieces("a\u00DFb\u00DFc,sS", "ss", S, 1)
  Next S
  Console.WriteLine "limits" & R
  Console.WriteLine "inside " & Pieces("\u00DF\u00DF\u00DF", "s", -1, 1) & " " & Pieces("\u00DF\u00DF\u00DF", "ssss", -1, 1) & " " & Pieces("x\u00DFy", "S", -1, 1)
  Console.WriteLine "case " & Pieces("aXbxc", "x", -1, 1) & " " & Pieces("aXbxc", "x", 2, 1) & " " & Pieces("aXbxc", "x", -1, 0) & " " & Pieces("Stra\u00DFe", "SS", -1, 1)
  Console.WriteLine "edges " & Pieces("abc", "", -1, 1) & " " & Pieces("", "b", -1, 1) & " " & Pieces("abc", "B", 0, 1) & " " & Pieces("abc", "ABC", -1, 1)
  Console.WriteLine "locales " & Pieces("x\u00E6y", "AE", -1, 1) & " " & Pieces("x\u00E6y", "AE", -1, &H409) & " " & Pieces("x\u00E6y", "AE", -1, 2) & " " & Pieces("x\u00DFy", "sz", -1, &HC07) & " " & Pieces("x\u00DFy", "SS", -1, &H1007)
  C = 1
  V = "aBcb"
  Console.WriteLine "variable " & Join(Split("aBcb", "b", -1, C), ",") & " " & Join(Split(V, "B", , C), ",") & " " & Join(Split(V, "B", Compare:=vbTextCompare), ",")
End Sub

'Text from a pattern: \uXXXX is the character of that code.
Private Function U(ByVal S As String) As String
  Dim I As Long
  Dim R As String
  I = 1
  Do While (I <= Len(S))
    If (Mid$(S, I, 2) = "\u") Then
      R = R & ChrW$(CLng("&H" & Mid$(S, I + 2, 4)))
      I = (I + 6)
    Else
      R = R & Mid$(S, I, 1)
      I = (I + 1)
    End If
  Loop
  U = R
End Function

'Text as a pattern: a character outside 32 to 126 is \uXXXX.
Private Function E(ByVal S As String) As String
  Dim I As Long
  Dim C As Long
  Dim R As String
  For I = 1 To Len(S)
    C = (AscW(Mid$(S, I, 1)) And 65535)
    If ((C < 32) Or (C > 126)) Then
      R = R & "\u" & Right$("000" & Hex$(C), 4)
    Else
      R = R & Mid$(S, I, 1)
    End If
  Next I
  E = R
End Function
