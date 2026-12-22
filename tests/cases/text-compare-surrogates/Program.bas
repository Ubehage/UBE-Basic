Attribute VB_Name = "Program"
'Text comparison of characters outside the BMP and of lone surrogates in InStr, InStrRev and Replace: a pair is one
'character, lowered as Windows lowers it (only Deseret, U+10400 to U+10427, has a lower case there), a lone
'surrogate stays itself; U+212A (Kelvin) and U+0130 are not lowered to k and i. Each line: its number, the VarType of
'the result and the result.
Option Explicit

Private Sub Show(ByVal Name As String, V As Variant)
  Console.WriteLine Name & ": " & CStr(VarType(V)) & " " & IIf(IsNull(V), "Null", CStr(V & ""))
End Sub

Sub Main()
  Dim V As Variant
  Console.Show
  On Error Resume Next
  Err.Clear
  V = Empty
  V = InStr(1, ChrW(&HD801) & ChrW(&HDC00), ChrW(&HD801) & ChrW(&HDC28), 1)
  If Err.Number <> 0 Then Console.WriteLine "24: error " & CStr(Err.Number) Else Show "24", V
  Err.Clear
  V = Empty
  V = InStr(1, "x" & ChrW(&HD801) & ChrW(&HDC28), ChrW(&HD801) & ChrW(&HDC00), 1)
  If Err.Number <> 0 Then Console.WriteLine "25: error " & CStr(Err.Number) Else Show "25", V
  Err.Clear
  V = Empty
  V = InStrRev(ChrW(&HD801) & ChrW(&HDC00), ChrW(&HD801) & ChrW(&HDC28), -1, 1)
  If Err.Number <> 0 Then Console.WriteLine "26: error " & CStr(Err.Number) Else Show "26", V
  Err.Clear
  V = Empty
  V = Replace("a" & ChrW(&HD801) & ChrW(&HDC00) & "b", ChrW(&HD801) & ChrW(&HDC28), "#", 1, -1, 1)
  If Err.Number <> 0 Then Console.WriteLine "27: error " & CStr(Err.Number) Else Show "27", V
  Err.Clear
  V = Empty
  V = InStr(1, ChrW(&HDC00), ChrW(&HDC28), 1)
  If Err.Number <> 0 Then Console.WriteLine "28: error " & CStr(Err.Number) Else Show "28", V
  Err.Clear
  V = Empty
  V = InStr(1, ChrW(&H212A), "k", 1)
  If Err.Number <> 0 Then Console.WriteLine "29: error " & CStr(Err.Number) Else Show "29", V
  Err.Clear
  V = Empty
  V = InStr(1, ChrW(&H130), "i", 1)
  If Err.Number <> 0 Then Console.WriteLine "30: error " & CStr(Err.Number) Else Show "30", V
  Err.Clear
  V = Empty
  V = InStr(1, ChrW(&HD801) & ChrW(&HDC00), ChrW(&HD801) & ChrW(&HDC00), 1)
  If Err.Number <> 0 Then Console.WriteLine "31: error " & CStr(Err.Number) Else Show "31", V
  Err.Clear
  V = Empty
  V = InStr(1, "AB" & ChrW(&HD801), "b" & ChrW(&HD801), 1)
  If Err.Number <> 0 Then Console.WriteLine "32: error " & CStr(Err.Number) Else Show "32", V
End Sub
