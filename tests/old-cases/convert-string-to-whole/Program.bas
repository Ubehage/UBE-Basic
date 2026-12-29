Private Passed As Long
Private Failed As String

Sub Expect(ByVal S As String, ByVal Expected As LongLong)
  Dim L As LongLong
  L = -77
  Err.Clear
  L = S
  If Err.Number = 0 And L = Expected Then
    Passed = Passed + 1
  Else
    Failed = Failed & "[" & S & "]"
  End If
End Sub

Function Main() As Long
  Expect "100", 100
  Expect " 100 ", 100
  Expect ChrW$(9) & "7" & ChrW$(9), 7
  Expect "-5", -5
  Expect "+5", 5
  Expect "- 5", -5
  Expect "00012", 12
  Expect "1.5", 2
  Expect "2.5", 2
  Expect "-2.5", -2
  Expect "3.5", 4
  Expect "2.51", 3
  Expect "2.49", 2
  Expect "0.5", 0
  Expect ".5", 0
  Expect ".51", 1
  Expect "5.", 5
  Expect "1e3", 1000
  Expect "1E3", 1000
  Expect "1.5e1", 15
  Expect "1.25e1", 12
  Expect "25e-1", 2
  Expect "35E-1", 4
  Expect "1e+2", 100
  Expect "1e-9", 0
  Expect "0e999999999", 0
  Expect "0.000e5", 0
  Expect "&H10", 16
  Expect "&h1f", 31
  Expect "&HFFFF", -1
  Expect "&HFFFF&", 65535
  Expect "&H8000", -32768
  Expect "&H10000", 65536
  Expect "&HFFFFFFFF", -1
  Expect "&HFFFF%", -1
  Expect "&H1&&", 1
  Expect "&H100000000", 4294967296
  Expect "&HFFFFFFFFFFFFFFFF", -1
  Expect "&H7FFFFFFFFFFFFFFF", 9223372036854775807
  Expect "&H8000000000000000", -9223372036854775807 - 1
  Expect "&H0000000000000000001", 1
  Expect "&O17", 15
  Expect "&o177777", -1
  Expect "-&H10", -16
  Expect "9223372036854775807", 9223372036854775807
  Expect "-9223372036854775808", -9223372036854775807 - 1
  Expect "922337203685477580.7", 922337203685477581
  Expect "9223372036854775807.4", 9223372036854775807
  Expect "-9223372036854775808.5", -9223372036854775807 - 1
  Expect "0", 0
  Expect "-0", 0
  If Len(Failed) = 0 Then Main = Passed Else Main = 1000
End Function
