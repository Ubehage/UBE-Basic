Attribute VB_Name = "Module1"
'Format is fast: 50,000 calls each of ten formats (numbers, sections, dates, named formats, text) take well under
'1 s; each format's last result is written.
Option Explicit

Private Declare Function GetTickCount Lib "kernel32" () As Long

Private Const ROUNDS As Long = 50000

'Formats a value by a format ROUNDS times; writes the last result and adds the lengths to Total.
Private Sub Measure(ByVal Value As Variant, ByVal Pattern As String, ByRef Total As Double)
  Dim Index As Long
  Dim Text As String

  For Index = 1 To ROUNDS
    Text = Format$(Value, Pattern)
    Total = (Total + Len(Text))
  Next Index
  Console.WriteLine Pattern & ": " & Text
End Sub

Sub Main()
  Dim Moment As Date
  Dim Ticks As Long
  Dim Total As Double

  Console.Show
  Moment = (DateSerial(2026, 12, 14) + TimeSerial(13, 45, 30))
  Ticks = GetTickCount()
  Measure 1234567.891, "#,##0.00", Total
  Measure 42, "000000", Total
  Measure 0.256, "0.0%", Total
  Measure 12345.678, "0.00E+00", Total
  Measure -5.5, "#,##0.00;(#,##0.00);""zero""", Total
  Measure Moment, "yyyy-mm-dd hh:nn:ss", Total
  Measure Moment, "dddd, mmmm d, yyyy", Total
  Measure 1234.5, "Standard", Total
  Measure Moment, "Long Date", Total
  Measure "abc", "@@@@@@", Total
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 1000) Then
    Console.WriteLine "fast: " & CStr(Total)
  Else
    Console.WriteLine "slow: " & CStr(Total) & " in " & CStr(Ticks) & " ms"
  End If
End Sub
