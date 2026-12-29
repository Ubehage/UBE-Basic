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
  Dim S As String

  S = "E """ & F & """"
  S = S & " | 2026-12-07 14:05:09 " & FV(#12/7/2026 2:05:09 PM#, F)
  S = S & " | 2026-01-03 09:01:02 " & FV(#1/3/2026 9:01:02 AM#, F)
  S = S & " | 09:01:02 " & FV(#9:01:02 AM#, F)
  S = S & " | 2026-12-07 " & FV(#12/7/2026#, F)
  S = S & " | Date0 " & FV(CDate(0), F)
  S = S & " | 2000-01-01 23:59:59 " & FV(#1/1/2000 11:59:59 PM#, F)
  S = S & " | 1905-03-09 " & FV(#3/9/1905#, F)
  S = S & " | 2026-06-15 12:30:00 " & FV(#6/15/2026 12:30:00 PM#, F)
  Console.WriteLine S
End Sub

Sub Main()
  Dim V As Variant
  Dim D As Date
  Dim I As Integer
  Dim S As String

  Console.Show
  Row "General Date"
  Row "Long Date"
  Row "Medium Date"
  Row "Short Date"
  Row "Long Time"
  Row "Medium Time"
  Row "Short Time"
  Row "general date"
  Row "c"
  Row "d"
  Row "dd"
  Row "ddd"
  Row "dddd"
  Row "ddddd"
  Row "dddddd"
  Row "ddddddd"
  Row "w"
  Row "ww"
  Row "www"
  Row "m"
  Row "mm"
  Row "mmm"
  Row "mmmm"
  Row "mmmmm"
  Row "q"
  Row "qq"
  Row "y"
  Row "yy"
  Row "yyy"
  Row "yyyy"
  Row "yyyyy"
  Row "h"
  Row "hh"
  Row "hhh"
  Row "n"
  Row "nn"
  Row "nnn"
  Row "s"
  Row "ss"
  Row "sss"
  Row "t"
  Row "ttttt"
  Row "tttttt"
  Row "h:m:s"
  Row "hh:mm:ss"
  Row "hh:nn"
  Row "m/d/yy"
  Row "d-m-yyyy"
  Row "dd.mm.yyyy"
  Row "h mm"
  Row "hh mm"
  Row "mm ss"
  Row "mm:ss"
  Row "m s"
  Row "h m"
  Row "h""x""m"
  Row "h\mm"
  Row "h d m"
  Row "hh:mm:ss mm"
  Row "mm hh"
  Row "nn mm"
  Row "AM/PM"
  Row "am/pm"
  Row "A/P"
  Row "a/p"
  Row "AMPM"
  Row "ampm"
  Row "h AM/PM"
  Row "hh:mm AMPM"
  Row "h:nn a/p"
  Row "h:nn Am/pM"
  Row "h:nn A/p"
  Row "AM/PM h"
  Row "\d"
  Row "d"" day"" "
  Row "aaaa"
  Row "aaa"
  Row "dd/mm/yyyy"
  Row "hh:nn:ss"
  Row "hh\:nn"
  Row "dd\/mm"
  Row "yyyy-mm-dd hh:nn:ss"
  Row "dddd, d. mmmm yyyy"
  Row "dd.mm.yy ttttt"
  Row "c c"
  Row "x c"
  Row "0"
  Row "0.00"
  Row "#,##0.00"
  Row "General Number"
  Row "Fixed"
  Row "Yes/No"
  Row "@"
  Row "@@@@@@@@@@@@@@@@@@@@@@@"
  Row "!@@@"
  Row ">"
  Row "dddd;0"
  Row "0;dddd"
  Row "e"
  Row "dd x mm"
  Row "dd.mm.yyyy;;"
  Row "h:mm;;\z"
  Row "%d"
  Row "*d"
  Row "D"
  Row "DD MMMM YYYY HH:NN:SS"
  Row "W WW Q"
  Row "C"
  Row "ttttt Y"
  T "E Number 45000.75 yyyy-mm-dd hh:nn", 45000.75, "yyyy-mm-dd hh:nn"
  T "E Number -1.25 yyyy-mm-dd hh:nn", -1.25, "yyyy-mm-dd hh:nn"
  T "E Number -0.25 yyyy-mm-dd hh:nn", -0.25, "yyyy-mm-dd hh:nn"
  T "E Number 2958465.99999 yyyy-mm-dd hh:nn:ss", 2958465.99999, "yyyy-mm-dd hh:nn:ss"
  T "E Number 2958466 yyyy-mm-dd", 2958466, "yyyy-mm-dd"
  T "E Number -657434 yyyy-mm-dd", -657434, "yyyy-mm-dd"
  T "E Number -657435 yyyy-mm-dd", -657435, "yyyy-mm-dd"
  T "E Number 0.99999999 hh:nn:ss", 0.99999999, "hh:nn:ss"
  T "E Number 0.999994 hh:nn:ss", 0.999994, "hh:nn:ss"
  T "E Number 0.5000057870 hh:nn:ss (12:00:00.5)", 0.500005787037037, "hh:nn:ss"
  T "E Number 0.5000052 hh:nn:ss", 0.5000052, "hh:nn:ss"
  T "E Number 0.5000063 hh:nn:ss", 0.5000063, "hh:nn:ss"
  T "E Number 45000.75 General Date", 45000.75, "General Date"
  T "E Number 45000.75 Long Date", 45000.75, "Long Date"
  T "E Number 45000.75 Short Time", 45000.75, "Short Time"
  T "E Number 45000.75 c", 45000.75, "c"
  T "E Currency 45000.75 c", CCur(45000.75), "c"
  T "E True c", True, "c"
  T "E Empty c", V, "c"
  T "E Empty Long Date", V, "Long Date"
  V = Null
  T "E Null c", V, "c"
  V = Empty
  T "E String 2026-12-07 yyyy/mm/dd", "2026-12-07", "yyyy/mm/dd"
  T "E String 2026-12-07 dddd", "2026-12-07", "dddd"
  T "E String 07.12.2026 dd/mm/yyyy", "07.12.2026", "dd/mm/yyyy"
  T "E String 14:05 hh:nn:ss", "14:05", "hh:nn:ss"
  T "E String abc dddd", "abc", "dddd"
  T "E String 45000,75 yyyy-mm-dd", "45000,75", "yyyy-mm-dd"
  T "E String 2026-12-07 Long Date", "2026-12-07", "Long Date"
  T "E String 2026-12-07 0.00", "2026-12-07", "0.00"
  T "E String 2026-12-07 General Number", "2026-12-07", "General Number"
  T "E Date 2026-12-07 0.00", #12/7/2026#, "0.00"
  T "E Date 2026-12-07 14:05:09 0.00000", #12/7/2026 2:05:09 PM#, "0.00000"
  T "E Date 2026-12-07 #,##0", #12/7/2026#, "#,##0"
  T "E Date 1899-12-29 0.00 (negative date)", #12/29/1899#, "0.00"
  T "E Date 1899-12-29 06:00 0.00", #12/29/1899 6:00:00 AM#, "0.00"
  T "E Date 1899-12-29 06:00 General Number", #12/29/1899 6:00:00 AM#, "General Number"
  T "E Date 1899-12-29 06:00 General Date", #12/29/1899 6:00:00 AM#, "General Date"
  T "E Date 1899-12-29 06:00 hh:nn", #12/29/1899 6:00:00 AM#, "hh:nn"
  T "E Date 0100-01-01 General Date", #1/1/100#, "General Date"
  T "E Date 0100-01-01 yy y", #1/1/100#, "yy y"
  T "E Date 9999-12-31 23:59:59 General Date", #12/31/9999 11:59:59 PM#, "General Date"
  T "E Date 1929-06-15 yy", #6/15/1929#, "yy"
  T "E Date 2030-06-15 yy", #6/15/2030#, "yy"
  T "E Date 2026-02-28 y", #2/28/2026#, "y"
  T "E Date 2024-12-31 y", #12/31/2024#, "y"
  For I = 1 To 12
    D = DateSerial(2026, I, 1)
    S = S & " " & Esc(Format$(D, "mmm")) & "/" & Esc(Format$(D, "mmmm"))
  Next I
  Console.WriteLine "E months:" & S
  S = ""
  For I = 0 To 6
    D = DateSerial(2026, 12, (6 + I))
    S = S & " " & Esc(Format$(D, "ddd")) & "/" & Esc(Format$(D, "dddd"))
  Next I
  Console.WriteLine "E days from Sunday 2026-12-06:" & S
  Console.WriteLine "E Format$(Now) length " & CStr(Len(Format$(Now)))
End Sub
