Attribute VB_Name = "Numbers"
' Prints the metrics, the widths of characters and of kerned pairs of many fonts and sizes; the same program for Windows (real GDI) and Linux.
' Numbers [folder with the fonts' files, Windows only]
Option Explicit
Option Console
#If Win32 Then
Private Declare Function AddFontResourceExW Lib "gdi32" (ByVal Name As LongPtr, ByVal Flags As Long, ByVal Reserved As LongPtr) As Long
#End If

Sub Main()
    Dim dc As LongLong, t(0 To 14) As Long, z(0 To 1) As Long, e As Long, v As Variant, k As Long, i As Long, s As String, p As String, f As LongLong, c As String, w As Long, tot As Long, r(0 To 3) As Long, y As Long
    Console.Show
#If Win32 Then
    p = Dir$(Command$ & "\*.ttf")
    Do While p <> ""
        s = Command$ & "\" & p
        AddFontResourceExW StrPtr(s), 16, 0
        p = Dir$
    Loop
#End If
    dc = Win32.CreateCompatibleDC(0)
    For Each v In Array("Liberation Sans", "Liberation Serif", "Liberation Mono", "DejaVu Sans", "Arial", "Times New Roman", "Courier New", "MS Sans Serif", "Tahoma", "Segoe UI", "Verdana")
        For k = 0 To 3
            For e = -40 To 40
                If e < -5 Or e > 9 Then
                    s = v
                    f = Win32.CreateFontW(e, 0, 0, 0, IIf(k And 1, 700, 400), k And 2, 0, 0, 0, 0, 0, 0, 0, StrPtr(s))
                    Win32.SelectObject dc, f
                    Win32.GetTextMetricsW dc, VarPtr(t(0))
                    Console.WriteLine "M " & v & " " & e & " " & k & " : " & t(0) & " " & t(1) & " " & t(2) & " " & t(3) & " " & t(4) & " " & t(5) & " " & t(6) & " " & t(7) & " " & t(8) & " " & Hex$(t(13))
                    s = "W " & v & " " & e & " " & k & " :"
                    For i = 32 To 126
                        c = ChrW$(i)
                        Win32.GetTextExtentPoint32W dc, StrPtr(c), 1, VarPtr(z(0))
                        s = s & " " & z(0)
                    Next
                    Console.WriteLine s
                    s = "K " & v & " " & e & " " & k & " :"
                    For i = 1 To 24
                        c = Mid$("AVAWAYLTTorAP,r.WaTyVo11FAYoTAy.LYLVPAovF.", i * 2 - 1, 2)
                        If c <> "" Then
                            r(2) = 0
                            Win32.DrawTextW dc, StrPtr(c), 2, VarPtr(r(0)), &HC20
                            s = s & " " & r(2)
                        End If
                    Next
                    Console.WriteLine s
                    Win32.DeleteObject f
                End If
            Next
        Next
    Next
End Sub
