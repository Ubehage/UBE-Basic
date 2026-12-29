Attribute VB_Name = "Layout"
' Compares the layout of GdiText with Windows' DrawText, TabbedTextOut and extents: random texts, flags and rectangles.
' Layout [first] [how many] [flags that are never set] : seeds.
Option Explicit
Option Console
Private Declare Function DrawTextW Lib "user32" (ByVal Dc As LongPtr, ByVal S As LongPtr, ByVal N As Long, ByVal R As LongPtr, ByVal F As Long) As Long
Private Declare Function TabbedTextOutW Lib "user32" (ByVal Dc As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal S As LongPtr, ByVal N As Long, ByVal C As Long, ByVal L As LongPtr, ByVal O As Long) As Long
Private Declare Function GetTabbedTextExtentW Lib "user32" (ByVal Dc As LongPtr, ByVal S As LongPtr, ByVal N As Long, ByVal C As Long, ByVal L As LongPtr) As Long
Private Declare Function GetTextExtentExPointW Lib "gdi32" (ByVal Dc As LongPtr, ByVal S As LongPtr, ByVal N As Long, ByVal Most As Long, ByVal Fit As LongPtr, ByVal Dx As LongPtr, ByVal Size As LongPtr) As Long

Private Const WX As Long = 420
Private Const HY As Long = 260
Dim mDc(0 To 1) As LongLong, mBits(0 To 1) As LongLong, bad As Long, seen As Long
Dim mFonts(0 To 7) As LongLong, mOff As Long, mOn As Long, mSkip As Boolean

Function Pick(ByVal N As Long) As Long
    Pick = Int(Rnd * N)
End Function
Function RandomText() As String
    Dim i As Long, n As Long, s As String, sort As Long
    sort = Pick(4): n = Pick(IIf(Pick(4) = 0, 90, 24))
    For i = 1 To n
        Select Case Pick(IIf(sort = 0, 26, 18))
        Case 0 To 3: s = s & " "
        Case 4: s = s & IIf(sort > 1, " ", "&")
        Case 5: s = s & "AVTo"
        Case 6 To 8: s = s & Mid$("fjWMiltyr.,-T", Pick(13) + 1, 1)
        Case 18, 19: s = s & vbTab
        Case 20: s = s & vbCr
        Case 21: s = s & vbLf
        Case 22: s = s & vbCrLf
        Case 23: s = s & "&&"
        Case 24: s = s & "& "
        Case 25: s = s & "-"
        Case Else: s = s & Chr$(97 + Pick(26))
        End Select
    Next
    RandomText = s
End Function
Function Shown(ByVal S As String) As String
    Shown = Replace(Replace(Replace(S, vbCr, "\r"), vbLf, "\n"), vbTab, "\t")
End Function
Function FlagText(ByVal F As Long) As String
    Dim v As Variant, i As Long
    v = Array("CENTER", "RIGHT", "VCENTER", "BOTTOM", "WORDBREAK", "SINGLE", "TABS", "TABSTOP", "NOCLIP", "EXTLEAD", "CALC", "NOPREFIX", "INTERNAL", "EDIT", "PATHELL", "ENDELL", "MODIFY", "RTL", "WORDELL", "NOFULL", "HIDEPRE", "PREONLY")
    For i = 0 To 21: If F And 2 ^ i Then FlagText = FlagText & " " & v(i)
    Next
End Function
Sub Wipe()
    Dim k As Long
    Win32.GdiFlush
    For k = 0 To 1: FillL mBits(k), WX * CLngLng(HY), &HFFFFFF: Next
End Sub
Function Differ() As String
    Dim x As Long, y As Long, n As Long, p As LongLong, first As String, a As Long, b As Long, x1 As Long, x2 As Long, y1 As Long, y2 As Long
    Win32.GdiFlush
    x1 = 9999: y1 = 9999
    For y = 0 To HY - 1: For x = 0 To WX - 1
        p = (y * WX + x) * 4&
        a = PeekL(mBits(0) + p) And &HFFFFFF: b = PeekL(mBits(1) + p) And &HFFFFFF
        If a <> b Then
            n = n + 1
            If x < x1 Then x1 = x
            If x > x2 Then x2 = x
            If y < y1 Then y1 = y
            If y > y2 Then y2 = y
        End If
    Next: Next
    If n > 0 Then Differ = n & " pixels in " & x1 & "," & y1 & ".." & x2 & "," & y2
End Function
Sub ShowLines(ByVal S As String, ByVal F As Long, ByVal W As Long)
    Dim i As Long, k As Long, r(0 To 3) As Long, h As Long, t As String, high As Long, tm(0 To 14) As Long
    Win32.GetTextMetricsW mDc(0), VarPtr(tm(0))
    For k = 0 To 1
        t = ""
        For i = 1 To Len(S)
            r(0) = 0: r(1) = 0: r(2) = W: r(3) = 100
            If k = 0 Then h = DrawTextW(mDc(0), StrPtr(S), i, VarPtr(r(0)), 256 Or F) Else h = GdiText.DrawTextW(mDc(1), StrPtr(S), i, VarPtr(r(0)), 256 Or F)
            t = t & Mid$(S, i, 1) & h \ tm(0)
        Next
        Console.WriteLine "      " & Shown(t)
    Next
End Sub
Function Ink(ByVal K As Long, ByVal Y1 As Long, ByVal High As Long) As String
    Dim x As Long, y As Long, a As Long, z As Long, l As Long
    For l = 0 To 7
        a = -1
        For x = 0 To WX - 1: For y = Y1 + l * High To Y1 + (l + 1) * High - 1
            If y >= 0 And y < HY Then
                If (PeekL(mBits(K) + (y * WX + x) * 4&) And &HFFFFFF) <> &HFFFFFF Then z = x: If a < 0 Then a = x
            End If
        Next: Next
        If a >= 0 Then Ink = Ink & " " & a & "-" & z Else Ink = Ink & " ."
    Next
End Function
Function LinesOf(ByVal H As Long, ByVal F As Long) As Long
    Dim tm(0 To 14) As Long
    Win32.GetTextMetricsW mDc(0), VarPtr(tm(0))
    LinesOf = H \ tm(0): If LinesOf < 1 Then LinesOf = 1
End Function
Sub Fail(ByVal Seed As Long, ByVal What As String)
    bad = bad + 1
    If bad <= 25 Then Console.WriteLine "FAIL " & Seed & " " & What
End Sub
Sub One(ByVal Seed As Long)
    Dim s As String, f As Long, r(0 To 1, 0 To 3) As Long, q(0 To 3) As Long, h(0 To 1) As Long, k As Long, i As Long, t As String, what As String, z(0 To 1) As Long
    Dim font As Long, stops(0 To 3) As Long, c As Long, o As Long, d(0 To 1, 0 To 200) As Long, fit(0 To 1) As Long, w As Long
    Rnd -1: Randomize Seed
    s = RandomText()
    font = Pick(8)
    For k = 0 To 1: Win32.SelectObject mDc(k), mFonts(font): Next
    f = Choose(Pick(3) + 1, 0, 1, 2)
    If Pick(3) = 0 Then f = f Or Choose(Pick(3) + 1, 4, 8, 12)
    If Pick(2) = 0 Then f = f Or 16
    If Pick(3) = 0 Then f = f Or 32
    If Pick(3) = 0 Then f = f Or 64
    If Pick(3) = 0 Then f = f Or 256
    If Pick(6) = 0 Then f = f Or 512
    If Pick(3) = 0 Then f = f Or 1024
    If Pick(3) = 0 Then f = f Or 2048
    If Pick(8) = 0 Then f = f Or &H2000
    If Pick(6) = 0 Then f = f Or &H8000&
    If Pick(6) = 0 Then f = f Or &H40000
    If Pick(6) = 0 Then f = f Or &H100000
    If Pick(12) = 0 Then f = f Or &H200000
    f = (f And Not mOff) Or mOn
    q(0) = 30 + Pick(20): q(1) = 20 + Pick(20): q(2) = q(0) + Pick(IIf(Pick(2) = 0, 60, 300)): q(3) = q(1) + Pick(IIf(Pick(2) = 0, 30, 200))
    what = "font " & font & " [" & Shown(s) & "]" & FlagText(f) & " in " & q(0) & "," & q(1) & "," & q(2) & "," & q(3) & ": "
    Wipe
    For k = 0 To 1
        For i = 0 To 3: r(k, i) = q(i): Next
        For i = 0 To 3: q(i) = r(k, i): Next
        If k = 0 Then h(k) = DrawTextW(mDc(k), StrPtr(s), Len(s), VarPtr(q(0)), f) Else h(k) = GdiText.DrawTextW(mDc(k), StrPtr(s), Len(s), VarPtr(q(0)), f)
        For i = 0 To 3: c = q(i): q(i) = r(k, i): r(k, i) = c: Next
    Next
    seen = seen + 1
    t = ""
    If h(0) <> h(1) Then t = " height " & h(0) & " / " & h(1)
    For i = 0 To 3
        If r(0, i) <> r(1, i) Then t = t & " r" & i & " " & r(0, i) & " / " & r(1, i)
    Next
    If t = "" Then t = Differ()
    If t <> "" Then Fail Seed, what & t: If (f And &H410) = 16 And bad <= 25 Then Console.WriteLine "      " & Ink(0, q(1), h(1) / 1 \ LinesOf(h(1), font)) & " / " & Ink(1, q(1), h(1) \ LinesOf(h(1), font)): ShowLines s, f, q(2) - q(0)
    If Seed Mod 2 = 0 Or mSkip Then Exit Sub
    ' tabs
    s = Replace(Replace(s, vbCr, ""), vbLf, "")
    c = Pick(4): o = Choose(Pick(3) + 1, 0, 30, -7)
    w = 0
    For i = 0 To 3
        w = w + 10 + Pick(80)
        stops(i) = w: If Pick(6) = 0 Then stops(i) = -w
    Next
    If c = 1 Then stops(0) = Abs(stops(0))
    h(0) = GetTabbedTextExtentW(mDc(0), StrPtr(s), Len(s), c, VarPtr(stops(0))): h(1) = GdiText.GetTabbedTextExtentW(mDc(1), StrPtr(s), Len(s), c, VarPtr(stops(0)))
    what = "font " & font & " [" & Shown(s) & "] stops " & c & " " & stops(0) & "," & stops(1) & "," & stops(2) & "," & stops(3) & " origin " & o & ": "
    If h(0) <> h(1) Then Fail Seed, "extent " & what & Hex$(h(0)) & " / " & Hex$(h(1))
    Wipe
    h(0) = TabbedTextOutW(mDc(0), 30, 20, StrPtr(s), Len(s), c, VarPtr(stops(0)), o): h(1) = GdiText.TabbedTextOutW(mDc(1), 30, 20, StrPtr(s), Len(s), c, VarPtr(stops(0)), o)
    t = Differ()
    If h(0) <> h(1) Or t <> "" Then Fail Seed, "tabbed " & what & Hex$(h(0)) & " / " & Hex$(h(1)) & " " & t
    ' extents
    s = Replace(s, vbTab, "x"): w = Pick(200)
    GetTextExtentExPointW mDc(0), StrPtr(s), Len(s), w, VarPtr(fit(0)), VarPtr(d(0, 0)), VarPtr(q(0))
    For i = 0 To Len(s): d(0, i) = 0: Next
    GetTextExtentExPointW mDc(0), StrPtr(s), Len(s), w, VarPtr(fit(0)), VarPtr(stops(0)) * 0, VarPtr(q(0))
    GdiText.GetTextExtentExPointW mDc(1), StrPtr(s), Len(s), w, VarPtr(fit(1)), 0, VarPtr(q(2))
    If fit(0) <> fit(1) Or q(0) <> q(2) Or q(1) <> q(3) Then Fail Seed, "fit [" & s & "] in " & w & ": " & fit(0) & "," & q(0) & "x" & q(1) & " / " & fit(1) & "," & q(2) & "x" & q(3)
    seen = seen + 2
End Sub
Sub Main()
    Dim h(0 To 9) As Long, k As Long, i As Long, a() As String, first As Long, many As Long
    Console.Show
    a = Split(Command$ & "   ", " ")
    first = Val(a(0)): many = Val(a(1)): mOff = Val(a(2)): mOn = Val(a(3)): mSkip = a(4) <> ""
    If many = 0 Then many = 2000
    h(0) = 40: h(1) = WX: h(2) = -HY: h(3) = &H200001
    For k = 0 To 1
        mDc(k) = Win32.CreateCompatibleDC(0)
        Win32.SelectObject mDc(k), Win32.CreateDIBSection(mDc(k), VarPtr(h(0)), 0, VarPtr(mBits(k)), 0, 0)
        Win32.SetBkMode mDc(k), 1
    Next
    mFonts(0) = Win32.CreateFontW(-11, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("MS Sans Serif"))
    mFonts(1) = Win32.CreateFontW(-16, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("MS Sans Serif"))
    mFonts(2) = Win32.CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("Arial"))
    mFonts(3) = Win32.CreateFontW(-24, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("Times New Roman"))
    mFonts(4) = Win32.CreateFontW(-11, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("Tahoma"))
    mFonts(5) = Win32.CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("Courier New"))
    mFonts(6) = Win32.CreateFontW(-16, 0, 0, 0, 700, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("Arial"))
    mFonts(7) = Win32.CreateFontW(-15, 0, 0, 0, 400, 1, 0, 0, 0, 0, 0, 0, 0, StrPtr("Georgia"))
    For i = first To first + many - 1: One i: Next
    Console.WriteLine seen & " compared, " & bad & " failed"
End Sub
