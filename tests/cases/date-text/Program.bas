Option Explicit
'A String read into a Date (T19.7b): only ISO, the same on every PC (owner, 2026-12-11); anything else is error
'13, and the Date keeps its value.
Sub R(ByVal S As String)
  On Error Resume Next
  Dim D As Date
  Dim X As Double
  D = 7
  Err.Clear
  D = S
  X = D
  Console.WriteLine "'" & S & "' " & X & " err " & Err.Number
End Sub

Sub Main()
  On Error Resume Next
  Console.Show
  Dim D As Date
  R "2026-12-11": R "2026-12-11 14:30:05": R "14:30:05": R "14:30": R "  2026-12-11  ": R "0100-01-01": R "2026-1-5"
  R "9999-12-31 23:59:59": R "1899-12-30": R "1899-12-29 06:00:00": R "2024-02-29": R "2026-12-11 00:00:00": R "00:00"
  R "abc": R "": R "2026-13-01": R "2026-02-30": R "2025-02-29": R "10000-01-01": R "2026-12-11 25:00:00": R "2026-12-11T14:30:05"
  R "12/11/2026": R "11-12-2026": R "46367": R "1.5": R "2:30 PM": R "99-01-01": R "2026-12-11 14:60": R "2026-12-11 14:30:60"
  R "0099-12-31": R "2026-12-11 14": R "-2026-12-11": R "2026-12-11 14:30:05 PM"
  'A Date passed to a String and a String passed to a Date.
  D = "2026-12-11 14:30:05"
  Console.WriteLine "D " & D & " CStr " & CStr(D) & " Len " & Len(CStr(D))
  Console.WriteLine "Twice " & Twice("2026-12-11")
End Sub

Function Twice(ByVal D As Date) As String
  On Error Resume Next
  Twice = D & " / " & (D + 1)
End Function
