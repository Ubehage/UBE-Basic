'Empty in expressions: an empty Variant, as VB6 has it (measured 2026-12-18).
Option Explicit
Sub Main()
  Dim L As Long, S As String, D As Double, V As Variant
  Console.Show
  Console.WriteLine "left [" & Left$(Empty, 1) & "]"
  Console.WriteLine "ucase [" & UCase(Empty) & "] " & VarType(UCase(Empty))
  Console.WriteLine "mid [" & Mid$(Empty, 1) & "]"
  Console.WriteLine "cstr [" & CStr(Empty) & "]"
  Console.WriteLine "times " & (Empty * 2) & " " & VarType(Empty * 2)
  Console.WriteLine "neg " & (-Empty) & " " & VarType(-Empty)
  Console.WriteLine "not " & (Not Empty) & " " & VarType(Not Empty)
  Console.WriteLine "plusstr " & (Empty + "3") & " " & VarType(Empty + "3")
  Console.WriteLine "vartype " & VarType(Empty) & " " & TypeName(Empty)
  Console.WriteLine "isempty " & IsEmpty(Empty)
  D = Empty / 1: Console.WriteLine "div " & D
  Select Case 0
    Case Empty: Console.WriteLine "case0 match"
    Case Else: Console.WriteLine "case0 nomatch"
  End Select
  Select Case ""
    Case Empty: Console.WriteLine "casestr match"
    Case Else: Console.WriteLine "casestr nomatch"
  End Select
  S = "a" & Empty & "b": Console.WriteLine "mid concat [" & S & "]"
  Console.WriteLine "iif " & IIf(True, Empty, 1) & "|"
  Console.WriteLine "error [" & Error(Empty) & "]"
  Console.WriteLine "cmp " & (Empty < 1) & " " & (Empty = False) & " " & ("a" > Empty)
  Console.WriteLine "err " & Err.Number
End Sub
