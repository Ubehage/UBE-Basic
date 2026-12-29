Attribute VB_Name = "Samples"
' Draws texts in many fonts to a picture; the same program for Windows (real GDI) and Linux. Samples [which] [file.bmp]
Option Explicit
Option Console
Private Const WX As Long = 760
Private Const HY As Long = 760
Private mDc As LongLong, mBits As LongLong, mY As Long

Private Sub Say(ByVal Name As String, ByVal Px As Long, ByVal Weight As Long, ByVal Style As Long, ByVal S As String, Optional ByVal Flags As Long = 0)
    Dim f As LongLong, t(0 To 14) As Long, z(0 To 1) As Long, r(0 To 3) As Long, h As Long, got As String, n As Long, old As LongLong
    f = Win32.CreateFontW(-Px, 0, 0, 0, Weight, Style And 1, Style And 2, Style And 4, 0, 0, 0, 0, 0, StrPtr(Name))
    old = Win32.SelectObject(mDc, f)
    Win32.GetTextMetricsW mDc, VarPtr(t(0))
    Win32.GetTextExtentPoint32W mDc, StrPtr(S), Len(S), VarPtr(z(0))
    got = Space$(64)
    n = Win32.GetTextFaceW(mDc, 64, StrPtr(got))
    r(0) = 4: r(1) = mY: r(2) = WX - 4: r(3) = HY
    h = Win32.DrawTextW(mDc, StrPtr(S), Len(S), VarPtr(r(0)), Flags)
    Console.WriteLine Name & " " & Px & " " & Weight & " " & Style & " [" & Left$(got, n - 1) & "] h" & t(0) & " a" & t(1) & " d" & t(2) & " il" & t(3) & " el" & t(4) & " ave" & t(5) & " max" & t(6) & " " & Hex$(t(13)) & " ext " & z(0) & "x" & z(1) & " drew " & h
    mY = mY + h + 2
    Win32.SelectObject mDc, old
    Win32.DeleteObject f
End Sub

Sub Main()
    Dim h(0 To 9) As Long, a() As String, i As Long, v As Variant, s As String
    Console.Show
    a = Split(Command$ & "  ", " ")
    h(0) = 40: h(1) = WX: h(2) = -HY: h(3) = &H200001
    mDc = Win32.CreateCompatibleDC(0)
    Win32.SelectObject mDc, Win32.CreateDIBSection(mDc, VarPtr(h(0)), 0, VarPtr(mBits), 0, 0)
    FillL mBits, WX * CLngLng(HY), &HFFFFFF
    Win32.SetBkMode mDc, 1
    mY = 4
    s = "The quick brown fox jumps over the lazy dog 0123456789 &File E&xit AVATo Ty WMwm@ (a){b}[c]!?;:"
    Select Case Val(a(0))
    Case 0
        For Each v In Array(8, 11, 13, 16, 19, 21, 24, 32)
            Say "MS Sans Serif", CLng(v), 400, 0, s
        Next
        For i = 1 To 7: Say "MS Sans Serif", 11, IIf(i And 1, 700, 400), i And 6 Or (i \ 4), s: Next
        For Each v In Array("Microsoft Sans Serif", "Arial", "Tahoma", "Verdana", "Segoe UI", "Times New Roman", "MS Serif", "Courier New", "Courier", "Fixedsys", "Terminal", "System", "Small Fonts", "Georgia", "Trebuchet MS", "Comic Sans MS", "Calibri", "Consolas", "Lucida Console")
            Say CStr(v), 11, 400, 0, s
        Next
        Say "Nosuch Font", 11, 400, 0, s
    Case 1
        For Each v In Array("Arial", "Tahoma", "Verdana", "Segoe UI", "Times New Roman", "MS Serif", "Courier New", "Georgia", "Comic Sans MS")
            Say CStr(v), 13, 400, 0, s
            Say CStr(v), 13, 700, 0, s
            Say CStr(v), 13, 400, 1, s
            Say CStr(v), 21, 400, 6, "Under and out &Jgq 123"
        Next
    Case 2
        Say "Symbol", 16, 400, 0, "abcdefgABCDEFG 123"
        Say "Wingdings", 16, 400, 0, ChrW$(252) & ChrW$(251) & ChrW$(254) & "Jnol(" & ChrW$(232) & ChrW$(224)
        Say "Marlett", 16, 400, 0, "01234r5678ab"
        For i = 13 To 24 Step 11
        Say "MS Sans Serif", i, 400, 0, ChrW$(198) & "r" & ChrW$(248) & "sk" & ChrW$(248) & "bing " & ChrW$(196) & ChrW$(214) & ChrW$(220) & ChrW$(223) & " " & ChrW$(8364) & " " & ChrW$(8220) & "q" & ChrW$(8221) & ChrW$(8230)
        Say "Arial", i, 400, 0, "e" & ChrW$(769) & "A" & ChrW$(778) & "o" & ChrW$(776) & "n" & ChrW$(771) & "l" & ChrW$(769) & "c" & ChrW$(807) & "a" & ChrW$(803)
        Say "Arial", i, 400, 0, "Hebrew " & ChrW$(1513) & ChrW$(1500) & ChrW$(1493) & ChrW$(1501) & " (" & ChrW$(1506) & ChrW$(1493) & ") 123 end"
        Say "Arial", i, 400, 0, "Arabic " & ChrW$(1575) & ChrW$(1604) & ChrW$(1587) & ChrW$(1604) & ChrW$(1575) & ChrW$(1605) & " " & ChrW$(1593) & ChrW$(1604) & ChrW$(1610) & ChrW$(1603) & ChrW$(1605) & " 45 end"
        Say "Arial", i, 400, 0, "Greek " & ChrW$(945) & ChrW$(946) & ChrW$(947) & " Russian " & ChrW$(1046) & ChrW$(1080) & ChrW$(1074) & " Chinese " & ChrW$(20013) & ChrW$(25991) & " Japanese " & ChrW$(12405) & ChrW$(12441) & " Thai " & ChrW$(3609) & ChrW$(3657) & ChrW$(3635) & " Hindi " & ChrW$(2361) & ChrW$(2367)
        Say "Arial", i, 400, 0, "Emoji " & ChrW$(&HD83D) & ChrW$(&HDE00) & ChrW$(&HD83D) & ChrW$(&HDE80) & ChrW$(9731) & " math " & ChrW$(&HD835) & ChrW$(&HDD38) & ChrW$(8747) & ChrW$(8800)
        Next
    Case 3
        Win32.SetBkMode mDc, 2
        Win32.SetBkColor mDc, &H80FFFF
        Win32.SetTextColor mDc, &HC00000
        For Each v In Array("MS Sans Serif", "Arial", "Times New Roman")
            For i = 0 To 7
                Say CStr(v), 16, IIf(i And 1, 700, 400), i And 2 Or (i \ 4), "Opaque text, AVAW yes &file\?"
            Next
            s = "one" & vbTab & "two" & vbTab & "AVA three" & vbTab & "4"
            Win32.TextOutW mDc, 4, mY, StrPtr(s), 3
            Win32.TabbedTextOutW mDc, 60, mY, StrPtr(s), Len(s), 0, 0, 60
            mY = mY + 24
        Next
    End Select
    Win32.GdiFlush
    If a(1) <> "" Then SaveBmp a(1), mBits, WX, HY
End Sub
