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
  C = -1234.5678
  T "B """ & F & """ 0", CDbl(0), F
  T "B """ & F & """ 1234.5678", CDbl(1234.5678), F
  T "B """ & F & """ -1234.5678", CDbl(-1234.5678), F
  T "B """ & F & """ 0.5", CDbl(0.5), F
  T "B """ & F & """ -0.5", CDbl(-0.5), F
  T "B """ & F & """ 0.005", CDbl(0.005), F
  T "B """ & F & """ 1E+20", CDbl(1E+20), F
  T "B """ & F & """ True", True, F
  T "B """ & F & """ False", False, F
  T "B """ & F & """ Str 1234,5678", "1234,5678", F
  T "B """ & F & """ Str -0,5", "-0,5", F
  T "B """ & F & """ -0.004", CDbl(-0.004), F
  T "B """ & F & """ 1", CDbl(1), F
  T "B """ & F & """ -1", CDbl(-1), F
  T "B """ & F & """ 1E-20", CDbl(1E-20), F
  T "B """ & F & """ 0.000123", CDbl(0.000123), F
  T "B """ & F & """ Cur -1234.5678", C, F
  T "B """ & F & """ abc", "abc", F
End Sub

Sub Main()
  Dim V As Variant
  Dim C As Currency
  Console.Show
  Row "General Number"
  Row "Currency"
  Row "Fixed"
  Row "Standard"
  Row "Percent"
  Row "Scientific"
  Row "Yes/No"
  Row "True/False"
  Row "On/Off"
  Row "fixed"
  Row "FIXED"
  Row "currency"
  Row "yes/no"
  Row "general number"
  Row "STANDARD"
  Row "percent"
  Row "scientific"
  Row " Fixed"
  Row "Fixed "
  Row "GeneralNumber"
  C = -1234.5: T "Currency -1234.5 Currency", C, "Currency"
  C = 0.0049: T "Currency 0.0049 Currency", C, "Currency"
  T "Integer 5 Currency", 5, "Currency"
  T "Integer 5 Percent", 5, "Percent"
  T "Date Fixed", #12/7/2026 2:05:09 PM#, "Fixed"
  T "Date General Number", #12/7/2026 2:05:09 PM#, "General Number"
  T "Date Yes/No", #12/7/2026#, "Yes/No"
  T "Date 0 Yes/No", CDate(0), "Yes/No"
  T "String date General Number", "2026-12-07", "General Number"
  T "String date Fixed", "2026-12-07", "Fixed"
  T "Empty Fixed", V, "Fixed"
  T "Empty Yes/No", V, "Yes/No"
  V = Null
  T "Null Fixed", V, "Fixed"
  T "Null Currency", V, "Currency"
  T "1E+300 Standard", 1E+300, "Standard"
  T "1E+300 Currency", 1E+300, "Currency"
  T "123456789.125 Scientific", 123456789.125, "Scientific"
  T "0.000015 Scientific", 0.000015, "Scientific"
  T "-1234567.891 Standard", -1234567.891, "Standard"
  T "2.675 Fixed", 2.675, "Fixed"
  T "1.005 Fixed", 1.005, "Fixed"
  T "0.125 Fixed", 0.125, "Fixed"
  T "0.135 Fixed", 0.135, "Fixed"
  T "2.5 General Number", 2.5, "General Number"
  T "1/3 General Number", (1 / 3), "General Number"
  T "String True General Number", "True", "General Number"
  T "String abc Yes/No", "abc", "Yes/No"
  T "String 0 Yes/No", "0", "Yes/No"
  T "String True Yes/No", "True", "Yes/No"
  C = 922337203685477.5807@
  T "Currency max Currency", C, "Currency"
  T "Currency max 0%", C, "0%"
  T "Currency max 0.00", C, "0.00"
  T "Currency max 0", C, "0"
End Sub
