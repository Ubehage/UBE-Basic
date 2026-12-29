Option Explicit
'Where UBE's date functions differ from VB6 on purpose (LANGUAGE.md, Date): DateSerial takes the year as
'written (owner, 2026-12-11), a number too large for a Date is error 6 also in Year, and Val reads a Date's ISO
'text.
Dim S As String

Function T(ByVal X As Date) As String
  T = CStr(CDbl(X))
End Function

Sub W(ByVal L As String)
  Console.WriteLine L & ": " & S & " err " & Err.Number
  S = "-"
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim D As Date
  On Error Resume Next
  D = #12/11/2026 2:30:05 PM#
  S = "-"
  S = T(DateSerial(30, 1, 1)): W "DateSerial 30"
  S = T(DateSerial(0, 1, 1)): W "DateSerial 0"
  S = T(DateSerial(99, 1, 1)): W "DateSerial 99"
  S = T(DateSerial(-1, 1, 1)): W "DateSerial -1"
  S = T(DateSerial(99, 13, 1)): W "DateSerial 99 13"
  S = T(DateSerial(100, 0, 1)): W "DateSerial 100 0"
  S = T(DateSerial(2026, -24300, 1)): W "DateSerial months below 100"
  S = Year(3000000): W "Year 3000000"
  S = Year(-657435): W "Year -657435"
  S = Val(D): W "Val D"
End Sub
