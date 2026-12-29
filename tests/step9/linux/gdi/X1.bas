Attribute VB_Name = "X1"
Option Explicit
' What T2 does not reach: SaveDC and RestoreDC, regions, top-down DIBs, old metafile handles, and the extras for windows
Private Declare PtrSafe Function GetRegionData Lib "gdi32" (ByVal h As LongPtr, ByVal n As Long, ByVal p As LongPtr) As Long
Private mSeed As LongLong
Private mTouches As Long
Private Function R(ByVal N As Long) As Long
    mSeed = (mSeed * 1103515245 + 12345) And 2147483647
    R = (mSeed \ 65536) Mod N
End Function
Private Sub Say(ByVal S As String, ByVal Good As Boolean)
    Console.WriteLine IIf(Good, "ok     ", "WRONG  ") & S
End Sub
Private Function Touched(ByVal A As LongPtr, ByVal B As Long, ByVal C As LongPtr, ByVal D As LongPtr) As LongPtr
    mTouches = mTouches + 1
End Function
Private Sub Stock(ByVal Tb As LongPtr)
End Sub
Private Function StockFont(ByVal Tb As LongPtr, ByVal Number As LongPtr, ByVal Font As LongPtr) As Long
    Dim h As LongLong
    h = 4711 + Number: W.CopyMemory Font, VarPtr(h), 8
End Function

Private Sub Regions()
    Dim a As LongLong, b As LongLong, g As LongLong, h As LongLong, i As Long, k As Long, bad As Long, v(0 To 3) As Long, m As Long, d(0 To 4999) As Long, x() As Long, n As Long, j As Long, r1 As Long, r2 As Long
    For k = 1 To 3000
        mSeed = k * 7919: R 2
        a = W.CreateRectRgn(0, 0, 0, 0): g = Gdi.CreateRectRgn(0, 0, 0, 0)
        For i = 1 To 6
            For j = 0 To 3: v(j) = R(50) - 5: Next
            m = 1 + R(4): If i = 1 Then m = 2
            b = W.CreateRectRgn(v(0), v(1), v(2), v(3)): h = Gdi.CreateRectRgn(v(0), v(1), v(2), v(3))
            r1 = W.CombineRgn(a, a, b, m): r2 = Gdi.CombineRgn(g, g, h, m)
            W.DeleteObject b: Gdi.DeleteObject h
            GetRegionData a, 20000, VarPtr(d(0)): n = Gdi.GdiRegionRects(g, x)
            If n <> d(2) Or r1 <> r2 Then
                bad = bad + 1
            Else
                For j = 0 To n * 4 - 1: If x(j) <> d(8 + j) Then bad = bad + 1: Exit For
                Next
            End If
        Next
        W.DeleteObject a: Gdi.DeleteObject g
    Next
    Say "regions: 18000 compared with Windows, different " & bad, bad = 0
End Sub

Private Function Make(ByVal Mine As Boolean, ByRef Bits As LongLong, ByVal Depth As Long) As LongLong
    Dim b(0 To 300) As Long, i As Long
    b(0) = 40: b(1) = 60: b(2) = -50: b(3) = 1 + Depth * 65536: For i = 0 To 255: b(10 + i) = i * &H10203: Next: If Depth = 1 Then b(11) = &HFFFFFF
    If Mine Then
        Make = Gdi.CreateCompatibleDC(0): Gdi.SelectObject Make, Gdi.CreateDIBSection(0, VarPtr(b(0)), 0, VarPtr(Bits), 0, 0)
    Else
        Make = W.CreateCompatibleDC(0): W.SelectObject Make, W.CreateDIBSection(0, VarPtr(b(0)), 0, VarPtr(Bits), 0, 0)
    End If
End Function

' top-down pictures of each depth, drawn on between SaveDC and RestoreDC
Private Sub States()
    Dim dep As Long, a As LongLong, g As LongLong, pa As LongLong, pg As LongLong, k As Long, i As Long, bad As Long, x(0 To 2999) As Long, y(0 To 2999) As Long, n As Long, v(0 To 3) As Long, p(0 To 3) As LongLong, q(0 To 3) As LongLong, first As String, c As Long, t As Long, values As Long
    For dep = 1 To 6
        c = Choose(dep, 1, 4, 8, 16, 24, 32): n = ((60 * c + 31) \ 32) * 50: bad = 0: values = 0: first = ""
        For i = 0 To 1: p(i) = W.CreatePen(0, i * 3 + 1, i * 255): q(i) = Gdi.CreatePen(0, i * 3 + 1, i * 255): Next
        For i = 2 To 3: p(i) = W.CreateSolidBrush(IIf(i = 2, &HFFFFFF, &H8020&)): q(i) = Gdi.CreateSolidBrush(IIf(i = 2, &HFFFFFF, &H8020&)): Next
        For k = 1 To 100
            mSeed = k * 7919 + dep: R 2
            a = Make(False, pa, c): g = Make(True, pg, c)
            For i = 1 To 40
                v(0) = R(60): v(1) = R(50): v(2) = R(60): v(3) = R(50)
                t = R(10): If InStr(Command$, CStr(t)) > 0 Then t = 10
                Select Case t
                Case 0: If W.SaveDC(a) <> Gdi.SaveDC(g) Then values = values + 1
                Case 1: t = -1 - R(2): If W.RestoreDC(a, t) <> Gdi.RestoreDC(g, t) Then values = values + 1
                Case 2: t = 1 + R(4): If W.RestoreDC(a, t) <> Gdi.RestoreDC(g, t) Then values = values + 1
                Case 3: t = R(4): W.SelectObject a, p(t): Gdi.SelectObject g, q(t)
                Case 4: W.IntersectClipRect a, v(0) \ 2, v(1) \ 2, v(2) + 10, v(3) + 10: Gdi.IntersectClipRect g, v(0) \ 2, v(1) \ 2, v(2) + 10, v(3) + 10
                Case 5: t = 1 + R(16): W.SetROP2 a, t: Gdi.SetROP2 g, t
                Case 6: W.SetViewportOrgEx a, v(0) \ 9, v(1) \ 9, 0: Gdi.SetViewportOrgEx g, v(0) \ 9, v(1) \ 9, 0
                Case 7: W.MoveToEx a, v(0), v(1), 0: Gdi.MoveToEx g, v(0), v(1), 0
                Case 8: W.LineTo a, v(2), v(3): Gdi.LineTo g, v(2), v(3)
                Case 9: W.Rectangle a, v(0), v(1), v(2), v(3): Gdi.Rectangle g, v(0), v(1), v(2), v(3)
                End Select
            Next
            W.GdiFlush: W.CopyMemory VarPtr(x(0)), pa, n * 4: W.CopyMemory VarPtr(y(0)), pg, n * 4
            For i = 0 To n - 1
                If ((x(i) Xor y(i)) And IIf(c = 32, &HFFFFFF, -1)) <> 0 Then bad = bad + 1: first = first & " " & k: Exit For
            Next
            W.DeleteDC a: Gdi.DeleteDC g
        Next
        Console.WriteLine first
        Say "SaveDC, RestoreDC and top-down pictures of " & c & " bits: 100 compared, different " & bad & ", results " & values, bad = 0 And values = 0
    Next
End Sub

Private Sub Windows1()
    Dim h(0 To 9) As Long, map As LongLong, bits As LongLong, dc As LongLong, rects(0 To 7) As Long, box(0 To 3) As Long, i As Long, x As Long, y As Long, p(0 To 9999) As Long, bad As Long, g(0 To 15) As Byte, c As Long, bk As Long, md As Long, is1 As Boolean
    h(0) = 40: h(1) = 100: h(2) = -100: h(3) = 1 + 32 * 65536
    map = Gdi.CreateDIBSection(0, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    rects(0) = 20: rects(1) = 20: rects(2) = 60: rects(3) = 40: rects(4) = 20: rects(5) = 40: rects(6) = 40: rects(7) = 70
    Gdi.GdiTouchProc = AddressOf Touched
    dc = Gdi.GdiWindowDc(map, 20, 20, VarPtr(rects(0)), 2)
    Say "nothing drawn: no dirty box", Not Gdi.GdiDirty(map, box)
    Gdi.GdiFill dc, -100, -100, 500, 500, 255
    Say "GdiTouched and its procedure: " & Gdi.GdiTouched & " " & mTouches, Gdi.GdiTouched = 1 And mTouches = 1
    Say "GdiPeek " & Gdi.GdiPeek(map, box) & " " & box(0) & " " & box(1) & " " & box(2) & " " & box(3), box(0) = 20 And box(1) = 20 And box(2) = 60 And box(3) = 70
    Say "GdiDirty after it, then none", Gdi.GdiDirty(map, box) And Not Gdi.GdiDirty(map, box) And Not Gdi.GdiPeek(map, box)
    W.CopyMemory VarPtr(p(0)), bits, 40000
    For i = 0 To 9999
        x = i Mod 100: y = i \ 100
        is1 = x >= 20 And y >= 20 And (x < 60 And y < 40 Or x < 40 And y < 70)
        If ((p(i) And &HFFFFFF) = &HFF0000) <> is1 Then bad = bad + 1
    Next
    Say "only the window's own rectangles are painted, wrong pixels " & bad, bad = 0
    Gdi.GdiMark map, 3, 4, 5, 6
    Say "GdiMark; the procedure is not called while GdiTouched is 1", Gdi.GdiDirty(map, box) And box(0) = 3 And box(3) = 6 And mTouches = 1
    Gdi.GdiTouched = 0
    g(5) = 255: g(6) = 128: Gdi.SetTextColor dc, &HFF00&: Gdi.GdiGlyph dc, 2, 3, VarPtr(g(0)), 4, 4, 4
    Say "GdiGlyph " & Hex$(Gdi.GetPixel(dc, 3, 4)) & " " & Hex$(Gdi.GetPixel(dc, 4, 4)) & " " & Hex$(Gdi.GetPixel(dc, 5, 4)) & ", touched again " & mTouches, _
        Gdi.GetPixel(dc, 3, 4) = &HFF00& And Gdi.GetPixel(dc, 5, 4) = 255 And mTouches = 2
    Say "the text outside the area is not drawn", Gdi.GetPixel(dc, 45, 45) = -1
    Gdi.SetBkColor dc, 7: Gdi.SetBkMode dc, 1: Gdi.DcTextLook dc, c, bk, md
    Say "DcTextLook", c = &HFF00& And bk = 7 And md = 1
    Gdi.GdiSetArea dc, map, 0, 0, VarPtr(rects(0)), 1
    Say "GdiSetArea keeps the colors", Gdi.SetTextColor(dc, 0) = &HFF00& And Gdi.GetPixel(dc, 30, 50) = -1 And Gdi.GetPixel(dc, 50, 30) = 255
    Gdi.GdiStockFont = AddressOf StockFont
    Say "GdiStockFont " & Gdi.GetStockObject(13), Gdi.GetStockObject(13) = 4724
    Gdi.GdiStockFont = 0
    Gdi.GdiScreen 120, 1000, 800
    Say "GetDeviceCaps", Gdi.GetDeviceCaps(dc, 88) = 120 And Gdi.GetDeviceCaps(dc, 8) = 1000 And Gdi.GetDeviceCaps(99, 88) = 0
End Sub

Private Sub Metas()
    Dim b() As Byte, e As LongLong, m As LongLong, dc As LongLong, box(0 To 3) As Long, pen As LongLong
    box(2) = 50: box(3) = 50
    Open "f1.emf" For Binary As #1: ReDim b(0 To LOF(1) - 1): Get #1, , b: Close #1
    e = Gdi.SetEnhMetaFileBits(UBound(b) + 1, VarPtr(b(0))): Say "the bytes of an EMF are not a WMF", e <> 0 And Gdi.SetMetaFileBitsEx(UBound(b) + 1, VarPtr(b(0))) = 0
    Open "f4.wmf" For Binary As #1: ReDim b(0 To LOF(1) - 1): Get #1, , b: Close #1
    m = Gdi.SetMetaFileBitsEx(UBound(b) + 1, VarPtr(b(0)))
    dc = Gdi.CreateCompatibleDC(0): pen = Gdi.CreatePen(0, 1, 5)
    Say "playing with the wrong handles gives 0", Gdi.PlayMetaFile(dc, e) = 0 And Gdi.PlayEnhMetaFile(dc, m, VarPtr(box(0))) = 0 And Gdi.PlayMetaFile(0, m) = 0 And Gdi.PlayEnhMetaFile(dc, pen, VarPtr(box(0))) = 0 And Gdi.PlayMetaFile(pen, m) = 0 And Gdi.PlayEnhMetaFile(dc, e, 0) = 0
    Say "deleting with the wrong function gives 0", Gdi.DeleteMetaFile(e) = 0 And Gdi.DeleteEnhMetaFile(m) = 0
    Say "deleting", Gdi.DeleteMetaFile(m) = 1 And Gdi.DeleteEnhMetaFile(e) = 1
    Say "old handles", Gdi.DeleteMetaFile(m) = 0 And Gdi.DeleteEnhMetaFile(e) = 0 And Gdi.PlayMetaFile(dc, m) = 0 And Gdi.PlayEnhMetaFile(dc, e, VarPtr(box(0))) = 0
End Sub

Sub Main()
    Console.Show
    If Command$ = "" Then Regions
    States
    If Command$ <> "" Then End
    Windows1
    Metas
End Sub
