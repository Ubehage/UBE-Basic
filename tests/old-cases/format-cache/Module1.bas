Attribute VB_Name = "Module1"
'Format keeps the last format it read (named or not, a number section, a date section) for the next call: formats
'that change from call to call, formats that differ only in case, and the same format with other values must each
'give what they give alone.
Option Explicit

Sub Main()
  Dim Styles(0 To 13) As String
  Dim Values(0 To 7) As Variant
  Dim Pass As Long
  Dim Index As Long
  Dim Item As Long
  Dim Line As String

  Console.Show
  Styles(0) = "#,##0.00"
  Styles(1) = "0.0%"
  Styles(2) = "#,##0.00;(#,##0.00);""zero"""
  Styles(3) = "000000"
  Styles(4) = "#,##0.00"
  Styles(5) = "0.00E+00"
  Styles(6) = "yyyy-mm-dd hh:nn:ss"
  Styles(7) = "hh:nn AM/PM"
  Styles(8) = "HH:NN am/pm"
  Styles(9) = "dddd d mmmm"
  Styles(10) = "Standard"
  Styles(11) = "standard"
  Styles(12) = "#,##0"
  Styles(13) = "0.###"
  Values(0) = 1234567.891
  Values(1) = -5.5
  Values(2) = 0
  Values(3) = 0.0004
  Values(4) = 2958465.5
  Values(5) = -0.004
  Values(6) = DateSerial(2026, 12, 14) + TimeSerial(13, 45, 30)
  Values(7) = DateSerial(1999, 1, 2) + TimeSerial(0, 5, 9)
  For Pass = 1 To 2
    For Index = 0 To 13
      Line = Styles(Index) & ":"
      For Item = 0 To 7
        Line = Line & " [" & Format$(Values(Item), Styles(Index)) & "]"
      Next Item
      Console.WriteLine Line
    Next Index
    For Item = 0 To 7
      Line = "mixed " & CStr(Item) & ":"
      For Index = 13 To 0 Step -1
        Line = Line & " [" & Format$(Values(Item), Styles(Index)) & "]"
      Next Index
      Console.WriteLine Line
    Next Item
  Next Pass
End Sub
