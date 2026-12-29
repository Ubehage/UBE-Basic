Attribute VB_Name = "Program"
'A Null written as a text argument of InStr or StrComp makes the result Null, as in VB6: InStr's text or the text it
'looks for, with or without a start and a compare value; either text of StrComp. Each line: its number, the VarType
'of the result and the result.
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
  V = InStr(1, Null, "b")
  If Err.Number <> 0 Then Console.WriteLine "1: error " & CStr(Err.Number) Else Show "1", V
  Err.Clear
  V = Empty
  V = InStr(Null, "b")
  If Err.Number <> 0 Then Console.WriteLine "2: error " & CStr(Err.Number) Else Show "2", V
  Err.Clear
  V = Empty
  V = InStr("abc", Null)
  If Err.Number <> 0 Then Console.WriteLine "3: error " & CStr(Err.Number) Else Show "3", V
  Err.Clear
  V = Empty
  V = InStr(1, "abc", Null)
  If Err.Number <> 0 Then Console.WriteLine "4: error " & CStr(Err.Number) Else Show "4", V
  Err.Clear
  V = Empty
  V = InStr(1, "abc", Null, 1)
  If Err.Number <> 0 Then Console.WriteLine "5: error " & CStr(Err.Number) Else Show "5", V
  Err.Clear
  V = Empty
  V = InStr(1, Null, "b", 1)
  If Err.Number <> 0 Then Console.WriteLine "6: error " & CStr(Err.Number) Else Show "6", V
  Err.Clear
  V = Empty
  V = StrComp(Null, "b")
  If Err.Number <> 0 Then Console.WriteLine "12: error " & CStr(Err.Number) Else Show "12", V
  Err.Clear
  V = Empty
  V = StrComp("a", Null)
  If Err.Number <> 0 Then Console.WriteLine "13: error " & CStr(Err.Number) Else Show "13", V
  Err.Clear
  V = Empty
  V = StrComp("a", Null, 1)
  If Err.Number <> 0 Then Console.WriteLine "14: error " & CStr(Err.Number) Else Show "14", V
End Sub
