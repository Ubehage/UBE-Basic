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

Private Sub Row(ByVal F As String)
  Dim C As Currency
  Dim V As Variant
  Dim S As String
  C = -1234.5678
  S = "C """ & F & """"
  S = S & " | 0 " & FV(CDbl(0), F)
  S = S & " | 1 " & FV(CDbl(1), F)
  S = S & " | -1 " & FV(CDbl(-1), F)
  S = S & " | 5 " & FV(CDbl(5), F)
  S = S & " | 0.5 " & FV(CDbl(0.5), F)
  S = S & " | 1.5 " & FV(CDbl(1.5), F)
  S = S & " | 2.5 " & FV(CDbl(2.5), F)
  S = S & " | -2.5 " & FV(CDbl(-2.5), F)
  S = S & " | -0.4 " & FV(CDbl(-0.4), F)
  Console.WriteLine S
  S = "C """ & F & """"
  S = S & " | 0.125 " & FV(CDbl(0.125), F)
  S = S & " | 0.135 " & FV(CDbl(0.135), F)
  S = S & " | 1.005 " & FV(CDbl(1.005), F)
  S = S & " | 2.675 " & FV(CDbl(2.675), F)
  S = S & " | -0.04 " & FV(CDbl(-0.04), F)
  S = S & " | 1E-6 " & FV(CDbl(0.000001), F)
  S = S & " | 1234567.891 " & FV(CDbl(1234567.891), F)
  S = S & " | -1234567.891 " & FV(CDbl(-1234567.891), F)
  S = S & " | Cur-1234.5678 " & FV(C, F)
  Console.WriteLine S
  S = "C """ & F & """"
  S = S & " | 1E15 " & FV(CDbl(1E+15), F)
  S = S & " | 1E20 " & FV(CDbl(1E+20), F)
  S = S & " | Str1234,5 " & FV("1234,5", F)
  S = S & " | Empty " & FV(V, F)
  S = S & " | True " & FV(True, F)
  S = S & " | 12345.6789 " & FV(CDbl(12345.6789), F)
  S = S & " | -0.5 " & FV(CDbl(-0.5), F)
  S = S & " | 0.05 " & FV(CDbl(0.05), F)
  V = Null
  S = S & " | Null " & FV(V, F)
  Console.WriteLine S
  S = "C """ & F & """"
End Sub

Sub Main()
  Console.Show
  Row "0"
  Row "0.00"
  Row "#"
  Row "#.##"
  Row "#,##0"
  Row "#,##0.00"
  Row "0%"
  Row "0.0%"
  Row "0.00E+00"
  Row "0.00E-00"
  Row "0.00e+00"
  Row "0.00e-00"
  Row "##0.0E+0"
  Row "0E+0"
  Row "#E+0"
  Row "0.###E+000"
  Row "000-00-0000"
  Row "$#,##0.00"
  Row "(#,##0)"
  Row "#,##0;(#,##0)"
  Row "0;-0;\z\e\r\o"
  Row "0;;"
  Row ";;;"
  Row "0;(0);""zero"";""null"""
  Row "0;;;""N"""
  Row "#,"
  Row "#,,"
  Row "0,,"
  Row "#,##0,"
  Row "0,0"
  Row ",0"
  Row "0.0,"
  Row "+0"
  Row "-0"
  Row "(0)"
  Row " 0 "
  Row "x0x"
  Row "abc0"
  Row "\x0"
  Row """text""0"
  Row "0""q"""
  Row "0.0#"
  Row "#.#0"
  Row ".00"
  Row "00."
  Row "0.0.0"
  Row "0..0"
  Row "text"
  Row "0000000000"
  Row "#0.00000000000000000000"
  Row "0%%"
  Row "%0"
  Row "0.00\%"
  Row "*0"
  Row "0_)"
  Row "0;"
  Row ";0"
  Row "0;0;0;0;0"
  Row "#,##0.00;;""zero"""
  Row "0.00;-0.00;"
  Row "\"
  Row "0\"
  Row """"
  Row "@0"
  Row "0@"
  Row "&0"
  Row "!0"
  Row "<0"
  Row "0E"
  Row "0E+"
  Row "0.0E+00%"
  Row "0,000"
  Row "0,0.00"
  Row "#,#"
  Row "#,##0.00 ""kr."""
  Row "0.00;0.00"
  Row "General Number;0"
End Sub
