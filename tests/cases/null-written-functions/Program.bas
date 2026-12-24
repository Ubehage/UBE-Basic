Attribute VB_Name = "Program"
Option Explicit
Sub Show(ByVal T As String, V As Variant)
  If Err.Number <> 0 Then
    Console.WriteLine T & ": err " & Err.Number
  ElseIf IsNull(V) Then
    Console.WriteLine T & ": " & VarType(V) & " Null"
  Else
    Console.WriteLine T & ": " & VarType(V) & " " & CStr(V)
  End If
  Err.Clear
End Sub
Sub Main()
  Dim V As Variant
  Dim L As Long
  Dim S As String
  Console.Show
  On Error Resume Next
  V = Empty: V = UCase(Null): Show "UCase(Null)", V
  V = Empty: V = LCase(Null): Show "LCase(Null)", V
  V = Empty: V = Left(Null, 1): Show "Left(Null, 1)", V
  V = Empty: V = Right(Null, 1): Show "Right(Null, 1)", V
  V = Empty: V = Mid(Null, 1): Show "Mid(Null, 1)", V
  V = Empty: V = Mid(Null, 1, 1): Show "Mid(Null, 1, 1)", V
  V = Empty: V = Trim(Null): Show "Trim(Null)", V
  V = Empty: V = LTrim(Null): Show "LTrim(Null)", V
  V = Empty: V = RTrim(Null): Show "RTrim(Null)", V
  V = Empty: V = Len(Null): Show "Len(Null)", V
  V = Empty: V = LenB(Null): Show "LenB(Null)", V
  V = Empty: V = Abs(Null): Show "Abs(Null)", V
  V = Empty: V = Int(Null): Show "Int(Null)", V
  V = Empty: V = Fix(Null): Show "Fix(Null)", V
  V = Empty: V = Hex(Null): Show "Hex(Null)", V
  V = Empty: V = Oct(Null): Show "Oct(Null)", V
  V = Empty: V = Str(Null): Show "Str(Null)", V
  V = Empty: V = CVar(Null): Show "CVar(Null)", V
  V = Empty: V = String(2, Null): Show "String(2, Null)", V
  V = Empty: V = Round(Null): Show "Round(Null)", V
  V = Empty: V = StrConv(Null, 1): Show "StrConv(Null, 1)", V
  V = Empty: V = Format(Null): Show "Format(Null)", V
  V = Empty: V = IIf(Null, 1, 2): Show "IIf(Null, 1, 2)", V
  V = Empty: V = IsNull(Null + 1): Show "IsNull(Null + 1)", V
  V = Empty: V = IsNull(-Null): Show "IsNull(-Null)", V
  V = Empty: V = TypeName(Null): Show "TypeName(Null)", V
  V = Empty: V = IsNumeric(Null): Show "IsNumeric(Null)", V
  V = Empty: V = IsEmpty(Null): Show "IsEmpty(Null)", V
  V = Empty: V = InStr(Null & "", "a"): Show "InStr(Null & """", ""a"")", V
  V = Empty: V = LCase(Null) & "x": Show "LCase(Null) & ""x""", V
  V = Empty: V = Len(Null & "ab"): Show "Len(Null & ""ab"")", V
End Sub
