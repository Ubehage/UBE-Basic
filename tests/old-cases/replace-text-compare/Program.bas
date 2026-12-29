Attribute VB_Name = "Program"
'Replace with its sixth argument, how to compare: 1 (vbTextCompare) by the user's regional settings (Danish on the
'PC where VB6 was measured), another value as that locale. Case is ignored and the text keeps its own case
'elsewhere; ligatures are spelled out (U+00DF as "ss"), and a match that starts or ends inside a spelled-out
'ligature is skipped; Start and Count as in a binary Replace.
Option Explicit

Private Function Swap(ByVal A As String, ByVal B As String, ByVal Start As Long, ByVal Count As Long, ByVal Compare As Long) As String
  On Error GoTo Failed
  Swap = "[" & E(Replace(U(A), U(B), "#", Start, Count, Compare)) & "]"
  Exit Function
Failed:
  Swap = "error " & CStr(Err.Number)
End Function

Sub Main()
  Dim S As Long
  Dim R As String
  Dim C As Long
  Dim V As Variant
  Console.Show
  R = ""
  For S = 1 To 7
    R = R & " " & Swap("a\u00DFb\u00DFc,sS", "ss", S, -1, 1)
  Next S
  Console.WriteLine "starts" & R
  R = ""
  For S = -1 To 4
    R = R & " " & Swap("a\u00DFb\u00DFc,sS", "ss", 1, S, 1)
  Next S
  Console.WriteLine "counts" & R
  Console.WriteLine "inside " & Swap("\u00DF\u00DF\u00DF", "s", 1, -1, 1) & " " & Swap("\u00DF\u00DF\u00DF", "sss", 1, -1, 1) & " " & Swap("\u00DF\u00DF\u00DF", "ssss", 1, -1, 1) & " " & Swap("x\u00DF", "xs", 1, -1, 1) & " " & Swap("\u00DFx", "sx", 1, -1, 1)
  Console.WriteLine "case " & Swap("aXbxc", "x", 1, -1, 1) & " " & Swap("aXbxc", "X", 3, 1, 1) & " " & Swap("aXbxc", "x", 1, -1, 0) & " " & Swap("Stra\u00DFe", "SS", 1, -1, 1)
  Console.WriteLine "edges " & Swap("abc", "b", 5, -1, 1) & " " & Swap("abc", "B", 4, -1, 1) & " " & Swap("abc", "", 1, -1, 1) & " " & Swap("abc", "B", 1, 0, 1) & " " & Swap("", "b", 1, -1, 1)
  Console.WriteLine "locales " & Swap("x\u00E6y", "AE", 1, -1, 1) & " " & Swap("x\u00E6y", "AE", 1, -1, &H409) & " " & Swap("x\u00E6y", "AE", 1, -1, 2) & " " & Swap("x\u00DFy", "sz", 1, -1, &HC07) & " " & Swap("x\u00DFy", "SS", 1, -1, &H1007)
  C = 1
  V = "aBcb"
  Console.WriteLine "variable " & Replace("aBcb", "b", "#", 1, -1, C) & " " & Replace(V, "B", "#", , , C) & " " & Replace(V, "B", "#", Compare:=vbTextCompare)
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
