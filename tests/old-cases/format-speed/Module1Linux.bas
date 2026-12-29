Attribute VB_Name = "Module1"
'Format is fast: 50,000 calls each of ten formats (numbers, sections, dates, named formats, text) take well under
'1 s; each format's last result is written.
'Linux's version: GetTickCount made of libc's clock_gettime (CLOCK_MONOTONIC, in milliseconds); the time limit is
'multiplied by UBE_TESTS_FACTOR when tests/run-tests.sh gives one (-t, for a slower machine such as a VM). Linux's
'Danish settings have no long date pattern, so "Long Date" shows the short date (LANGUAGE.md "Linux", approved).
Option Explicit

Private Type Timespec
  Sec As LongLong
  NSec As LongLong
End Type

Private Declare Function ClockGetTime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, T As Timespec) As Long

Private Const ROUNDS As Long = 50000

'The milliseconds of the system's monotonic clock (GetTickCount's place; a LongLong of all its seconds, so it never wraps,
'as GetTickCount's 32 bits do after 49 days).
Private Function GetTickCount() As LongLong
  Dim T As Timespec
  Call ClockGetTime(1, T)
  GetTickCount = ((T.Sec * 1000) + (T.NSec \ 1000000))
End Function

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
  Dim Ticks As LongLong
  Dim Total As Double
  Dim Factor As Double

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
  Factor = Val(Environ$("UBE_TESTS_FACTOR"))
  If (Factor < 1) Then Factor = 1
  If (Ticks < (1000 * Factor)) Then
    Console.WriteLine "fast: " & CStr(Total)
  Else
    Console.WriteLine "slow: " & CStr(Total) & " in " & CStr(Ticks) & " ms"
  End If
End Sub
