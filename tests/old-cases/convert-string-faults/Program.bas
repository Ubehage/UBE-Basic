Private Passed As Long
Private Failed As String

Sub Fault(ByVal S As String, ByVal Number As Long)
  On Error Resume Next
  Dim L As LongLong
  L = -77
  Err.Clear
  L = S
  If Err.Number = Number And L = -77 Then
    Passed = Passed + 1
  Else
    Failed = Failed & "[" & S & "]"
  End If
End Sub

Function Main() As Long
  On Error Resume Next
  Fault "", 13
  Fault "   ", 13
  Fault "abc", 13
  Fault "12abc", 13
  Fault "1,5", 13
  Fault "1,000", 13
  Fault "(5)", 13
  Fault "5-", 13
  Fault "$5", 13
  Fault "5%", 13
  Fault "5&", 13
  Fault "1 2", 13
  Fault "0x10", 13
  Fault "True", 13
  Fault "&", 13
  Fault "&H", 13
  Fault "&HG", 13
  Fault "&O8", 13
  Fault "&X10", 13
  Fault "1e", 13
  Fault "1e+", 13
  Fault "1e5x", 13
  Fault ".", 13
  Fault "+", 13
  Fault "-", 13
  Fault "1..2", 13
  Fault "1d2", 13
  Fault "&H10.5", 13
  Fault "--5", 13
  Fault "1" & ChrW$(160) & "2", 13
  Fault ChrW$(&HFF11), 13
  Fault "9223372036854775808", 6
  Fault "-9223372036854775809", 6
  Fault "9223372036854775807.5", 6
  Fault "1e19", 6
  Fault "99999999999999999999", 6
  Fault "&H10000000000000000", 6
  Fault "&H10000%", 6
  Fault "&H100000000&", 6
  Fault "-&H8000000000000000", 6
  Fault "1e999999999", 6
  If Len(Failed) = 0 Then Main = Passed Else Main = 1000
End Function
