Attribute VB_Name = "ThemeParts"
Option Explicit
Private Declare Function OpenThemeData Lib "uxtheme" (ByVal h As LongPtr, ByVal c As LongPtr) As LongPtr
Private Declare Function DrawThemeBackground Lib "uxtheme" (ByVal t As LongPtr, ByVal dc As LongPtr, ByVal p As Long, ByVal s As Long, ByVal r As LongPtr, ByVal c As LongPtr) As Long
Public Sub ThemePicture()
    Dim h(0 To 9) As Long, dc As LongLong, bits As LongLong, bmp As LongLong, t As LongLong, p As Variant, i As Long, s As Long, r(0 To 3) As Long, x As Long, y As Long, w As Variant, hh As Variant
    Dim b() As Byte, n As Long, q As Long
    MdiStart "out/th.txt", 7, False
    t = OpenThemeData(0, StrPtr("WINDOW"))
    MdiBench.Say "theme " & t
    h(0) = 40: h(1) = 700: h(2) = -900: h(3) = &H200001
    dc = Win32.CreateCompatibleDC(0)
    bmp = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    Win32.SelectObject dc, bmp
    r(2) = 700: r(3) = 900
    Win32.FillRect dc, VarPtr(r(0)), Win32.GetStockObject(0)
    p = Array(1, 2, 3, 5, 7, 8, 9, 10, 11, 12, 13, 15, 16, 17, 18, 19, 20, 21, 22)
    w = Array(100, 100, 100, 100, 8, 8, 100, 3, 3, 100, 32, 32, 16, 32, 32, 16, 16, 32, 16)
    hh = Array(31, 26, 28, 31, 20, 20, 8, 20, 20, 3, 18, 18, 16, 18, 18, 16, 16, 18, 16)
    For i = 0 To UBound(p)
        For s = 1 To 5
            r(0) = 4 + (s - 1) * 110: r(1) = 4 + i * 40: r(2) = r(0) + w(i): r(3) = r(1) + hh(i)
            q = DrawThemeBackground(t, dc, p(i), s, VarPtr(r(0)), 0)
        Next
    Next
    n = 700& * 900 * 4
    ReDim b(0 To 53 + n)
    MemInteger(VarPtr(b(0))) = &H4D42: MemLong(VarPtr(b(0)) + 2) = 54 + n: MemLong(VarPtr(b(0)) + 10) = 54
    MemCopy VarPtr(b(0)) + 14, VarPtr(h(0)), 40
    MemCopy VarPtr(b(0)) + 54, bits, n
    Open "out/th.bmp" For Binary Access Write As #1
    Put #1, , b
    Close #1
End Sub

' What Windows says of each place of a child's frame (WM_NCHITTEST), as rows of runs.
Public Sub HitMap()
    Dim st As Variant, i As Long, f As LongLong, c As LongLong, x As Long, y As Long, o(0 To 1) As Long, s As String, was As String, h As Long, n As Long, d As Long, ex As Long, r(0 To 3) As Long, k As Long
    MdiStart "out/ht.txt", 7, False
    st = Array("56CF0000", "56C80000", "56CB0000", "56C80000", "76CF0000", "57CF0000", "56C00000", "56CE0000")
    f = Win32.CreateWindowExW(0, StrPtr("Mdi.Child"), 0, &H10CF0000, 10, 10, 700, 600, 0, 0, SysInstance(), 0)
    For i = 0 To UBound(st)
        If i = 3 Then ex = 128 Else ex = 0
        c = Win32.CreateWindowExW(ex, StrPtr("Mdi.Child"), StrPtr("Text"), Val("&H" & st(i) & "&"), 0, 0, 240, 120, f, 0, SysInstance(), 0)
        MdiBench.Say "== " & st(i) & " ex " & ex
        Win32.GetWindowRect c, VarPtr(r(0))
        was = "": n = 0
        For y = 0 To 120
            s = "": h = -9: d = 0
            For x = 0 To 240
                k = Win32.SendMessageW(c, 132, 0, ((r(0) + x) And 65535) + ((r(1) + y) And 65535) * 65536^)
                If k <> h Then s = s & " " & x & ":" & k: h = k
            Next
            If s <> was Then MdiBench.Say y & " -" & s: was = s
        Next
        Win32.DestroyWindow c
    Next
End Sub

' CaptionHit against Windows' answer for each place of a child's frame.
Public Sub HitTest()
    Dim st As Variant, sz As Variant, i As Long, z As Long, f As LongLong, c As LongLong, x As Long, y As Long, h As Long, u As Long, ex As Long, r(0 To 3) As Long, n As Long, bad As Long, was As String, w As Long, hi As Long
    MdiStart "out/hit.txt", 7, False
    st = Array("56CF0000", "56C80000", "56CB0000", "56C80000", "76CF0000", "57CF0000", "56C00000", "56CE0000", "56CD0000", "76C80000", "56CC0000", "56CA0000", "56CF0000")
    sz = Array(240, 120, 136, 39, 400, 60, 139, 200)
    f = Win32.CreateWindowExW(0, StrPtr("Mdi.Child"), 0, &H10CF0000, 10, 10, 700, 600, 0, 0, SysInstance(), 0)
    For i = 0 To UBound(st)
        For z = 0 To 6 Step 2
            ex = IIf(i = 3 Or i = 12, 128, 0)
            c = Win32.CreateWindowExW(ex, StrPtr("Mdi.Child"), StrPtr("Text"), Val("&H" & st(i) & "&"), 0, 0, sz(z), sz(z + 1), f, 0, SysInstance(), 0)
            Win32.GetWindowRect c, VarPtr(r(0))
            w = r(2) - r(0): hi = r(3) - r(1)
            was = "": bad = 0
            For y = -1 To hi
                For x = -1 To w
                    n = n + 1
                    h = Win32.SendMessageW(c, 132, 0, ((r(0) + x) And 65535) + ((r(1) + y) And 65535) * 65536^)
                    u = Captions.CaptionHit(c, x, y)
                    If h <> u Then
                        bad = bad + 1
                        If was <> h & " " & u Then was = h & " " & u: If bad < 400 Then MdiBench.Say "     " & x & "," & y & " Windows " & h & ", ours " & u
                    End If
                Next
            Next
            MdiBench.Say st(i) & " ex " & ex & " " & w & "x" & hi & ": " & bad & " of " & (w + 2) * (hi + 2) & " places differ"
            Win32.DestroyWindow c
        Next
    Next
    MdiBench.Say n & " places"
End Sub
