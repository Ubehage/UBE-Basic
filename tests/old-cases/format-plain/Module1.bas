Attribute VB_Name = "Module1"
Option Explicit

Private Function Esc(ByVal S As String) As String
  Dim I As Long
  Dim C As Long
  Dim R As String

  For I = 1 To Len(S)
    C = (AscW(Mid$(S, I, 1)) And 65535)
    If ((C < 32) Or (C > 126)) Then
      R = R & "{" & Hex$(C) & "}"
    Else
      R = R & Mid$(S, I, 1)
    End If
  Next I
  Esc = R
End Function

Private Function FV(ByVal V As Variant, ByVal F As Variant) As String
  Dim R As String

  On Error Resume Next
  Err.Clear
  R = Format(V, F)
  If (Err.Number <> 0) Then
    FV = "err " & CStr(Err.Number)
  Else
    FV = "[" & Esc(R) & "]"
  End If
End Function

Private Function FN(ByVal V As Variant) As String
  Dim R As String

  On Error Resume Next
  Err.Clear
  R = Format(V)
  If (Err.Number <> 0) Then
    FN = "err " & CStr(Err.Number)
  Else
    FN = "[" & Esc(R) & "]"
  End If
End Function

Private Sub T(ByVal Title As String, ByVal V As Variant, ByVal F As Variant)
  Console.WriteLine Title & " -> " & FV(V, F)
End Sub

Private Sub N(ByVal Title As String, ByVal V As Variant)
  Console.WriteLine Title & " -> " & FN(V)
End Sub

Sub Main()
  Dim I As Integer
  Dim L As Long
  Dim B As Byte
  Dim D As Double
  Dim F As Single
  Dim C As Currency
  Dim V As Variant
  Dim S As String

  Console.Show
  I = 0: N "Integer 0", I
  I = -32768: N "Integer -32768", I
  L = 2147483647: N "Long max", L
  L = -1234567: N "Long -1234567", L
  B = 200: N "Byte 200", B
  N "Double 1.5", 1.5
  N "Double 0.1", 0.1
  N "Double 1/3", (1 / 3)
  N "Double 2/3", (2 / 3)
  N "Double 1E+20", 1E+20
  N "Double 1E-20", 1E-20
  N "Double 123456789012345", 123456789012345#
  N "Double 1234567890123456789", 1.23456789012346E+18
  N "Double -0.5", -0.5
  N "Double 0", 0#
  N "Double 1E+15", 1E+15
  N "Double 1E+14", 1E+14
  N "Double 1E-5", 0.00001
  N "Double 1234.5", 1234.5
  N "Double 9999999999999999", 1E+16
  N "Double 0.1+0.2", (0.1 + 0.2)
  F = 1.5: N "Single 1.5", F
  F = 0.1: N "Single 0.1", F
  F = (1 / 3): N "Single 1/3", F
  F = 12345678: N "Single 12345678", F
  C = 1234.5: N "Currency 1234.5", C
  C = -0.0001: N "Currency -0.0001", C
  C = 0: N "Currency 0", C
  N "Boolean True", True
  N "Boolean False", False
  N "Date 2026-12-07 14:05:09", #12/7/2026 2:05:09 PM#
  N "Date 2026-12-07", #12/7/2026#
  N "Date 09:01:02", #9:01:02 AM#
  N "Date 1899-12-30 12:00", #12:00:00 PM#
  N "Date 0100-01-01", #1/1/100#
  N "Date 9999-12-31 23:59:59", #12/31/9999 11:59:59 PM#
  N "String abc", "abc"
  N "String 12,5", "12,5"
  N "String 12.5", "12.5"
  N "String empty", ""
  N "String ' 12 '", " 12 "
  N "String 1e3", "1e3"
  N "String &H10", "&H10"
  N "String (5)", "(5)"
  N "String 5-", "5-"
  N "String kr. 5", "kr. 5"
  N "String 5 kr.", "5 kr."
  N "String True", "True"
  N "String 1.234,5", "1.234,5"
  N "String 2026-12-07", "2026-12-07"
  N "Empty", V
  V = Null: N "Null", V
  Console.WriteLine "Format$ 1.5 -> [" & Format$(1.5) & "]"
  Console.WriteLine "Format$ 1.5 0.00 -> [" & Format$(1.5, "0.00") & "]"
  Console.WriteLine "Format$ Null -> [" & Format$(V) & "]"
  Console.WriteLine "TypeName Format 123 -> " & TypeName(Format(123))
  Console.WriteLine "VarType Format Null -> " & CStr(VarType(Format(V)))
  S = "#,##0.0"
  Console.WriteLine "ByRef format -> [" & Format(1234.56, S) & "] " & S
  T "format Null", 1.5, V
  V = Empty
  T "format Empty", 1234.5, V
  T "format empty text", 1234.5, ""
  T "format 5", 1.5, 5
  T "format 0", 1234.5, 0
  T "format 0.5", 1234.5, 0.5
  T "format True", 1234.5, True
  T "format Chr(0)", 1.5, Chr$(0)
  T "format 0 Chr(0) 0", 1.5, "0" & Chr$(0) & "0"
  T "date format empty", #12/7/2026 2:05:09 PM#, ""
  T "True format empty", True, ""
End Sub
