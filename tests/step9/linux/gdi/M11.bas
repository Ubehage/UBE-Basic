Attribute VB_Name = "M11"
Option Explicit
' Metafiles made by Windows from random calls (or read from a file), played by Windows and by Gdi:
' M1 seed count kind op size shown    kind: w (WMF), e (EMF) or a file; op 0: all; size: 1 as it was recorded, 2 any
Private Declare PtrSafe Function CreateMetaFileW Lib "gdi32" (ByVal f As LongPtr) As LongPtr
Private Declare PtrSafe Function CloseMetaFile Lib "gdi32" (ByVal h As LongPtr) As LongPtr
Private Declare PtrSafe Function GetMetaFileBitsEx Lib "gdi32" (ByVal h As LongPtr, ByVal n As Long, ByVal p As LongPtr) As Long
Private Declare PtrSafe Function CreateEnhMetaFileW Lib "gdi32" (ByVal dc As LongPtr, ByVal f As LongPtr, ByVal r As LongPtr, ByVal d As LongPtr) As LongPtr
Private Declare PtrSafe Function CloseEnhMetaFile Lib "gdi32" (ByVal h As LongPtr) As LongPtr
Private Declare PtrSafe Function GetEnhMetaFileBits Lib "gdi32" (ByVal h As LongPtr, ByVal n As Long, ByVal p As LongPtr) As Long
Private Declare PtrSafe Function BeginPath Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function EndPath Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function CloseFigure Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function FillPath Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function StrokePath Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function StrokeAndFillPath Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function SelectClipPath Lib "gdi32" (ByVal dc As LongPtr, ByVal m As Long) As Long
Private Declare PtrSafe Function PolyBezier Lib "gdi32" (ByVal dc As LongPtr, ByVal p As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function PolyBezierTo Lib "gdi32" (ByVal dc As LongPtr, ByVal p As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function PolylineTo Lib "gdi32" (ByVal dc As LongPtr, ByVal p As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function PolyPolygon Lib "gdi32" (ByVal dc As LongPtr, ByVal p As LongPtr, ByVal c As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function StretchDIBits Lib "gdi32" (ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, _
    ByVal sx As Long, ByVal sy As Long, ByVal sw As Long, ByVal sh As Long, ByVal bits As LongPtr, ByVal info As LongPtr, ByVal u As Long, ByVal rop As Long) As Long
Private Declare PtrSafe Function SetDIBitsToDevice Lib "gdi32" (ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, _
    ByVal sx As Long, ByVal sy As Long, ByVal st As Long, ByVal n As Long, ByVal bits As LongPtr, ByVal info As LongPtr, ByVal u As Long) As Long
Private Declare PtrSafe Function ExtCreatePen Lib "gdi32" (ByVal s As Long, ByVal w As Long, ByVal b As LongPtr, ByVal n As Long, ByVal p As LongPtr) As LongPtr
Private Const WD As Long = 160
Private Const HT As Long = 120
Private mSeed As LongLong, mLog As String, mSrc As LongLong, mB(0 To 50) As Long, mBits As LongLong, mOp As Long
Private Function R(ByVal N As Long) As Long
    mSeed = (mSeed * 1103515245 + 12345) And 2147483647
    R = (mSeed \ 65536) Mod N
End Function
Private Function Col() As Long
    Select Case R(5)
    Case 0: Col = 0
    Case 1: Col = &HFFFFFF
    Case Else: Col = R(256) + R(256) * 256& + R(256) * 65536
    End Select
End Function
Private Sub Note(ByVal S As String)
    mLog = mLog & S & " | "
End Sub
Private Sub MakeDib(ByRef Dc As LongLong, ByRef Bits As LongLong, ByVal Mine As Boolean)
    Dim b(0 To 12) As Long
    b(0) = 40: b(1) = WD: b(2) = HT: b(3) = 1 + 32 * 65536
    If Mine Then
        Dc = Gdi.CreateCompatibleDC(0): Gdi.SelectObject Dc, Gdi.CreateDIBSection(0, VarPtr(b(0)), 0, VarPtr(Bits), 0, 0)
    Else
        Dc = W.CreateCompatibleDC(0): W.SelectObject Dc, W.CreateDIBSection(0, VarPtr(b(0)), 0, VarPtr(Bits), 0, 0)
    End If
End Sub
Private Sub Save(ByVal Name As String, ByVal Bits As LongLong)
    Dim b() As Byte, f As Integer
    ReDim b(0 To 53 + WD * HT * 4)
    b(0) = 66: b(1) = 77: b(10) = 54: b(14) = 40: b(18) = WD: b(22) = HT: b(26) = 1: b(28) = 32
    W.CopyMemory VarPtr(b(54)), Bits, WD * HT * 4
    f = FreeFile
    Open Name For Output As #f: Close #f
    Open Name For Binary As #f: Put #f, , b: Close #f
End Sub
Private Function SomePen() As LongLong
    Dim s As Long, n As Long, c As Long
    s = R(7): n = R(2): c = Col()
    If s >= 1 And s <= 4 Then
        n = 1
    ElseIf R(2) = 0 Then
        n = 2 + R(9)
    End If
    Note "pen " & s & "," & n & "," & Hex$(c)
    Dim lb(0 To 3) As Long
    lb(1) = c: n = 1 + R(9): s = &H10000 + R(3) * 256 + R(3) * 4096: Note "geometric " & Hex$(s) & " " & n
    SomePen = ExtCreatePen(s, n, VarPtr(lb(0)), 0, 0)
End Function
Private Sub Act(ByVal D As LongLong, ByVal O As Long, ByVal E As Boolean)
    Dim v(0 To 19) As Long, i As Long, s As String, c(0 To 2) As Long, m(0 To 5) As Single
    For i = 0 To 19: v(i) = R(130) - 8: s = s & " " & v(i): Next
    Note O & ":" & s
    Select Case O
    Case 1: W.MoveToEx D, v(0), v(1), 0: W.LineTo D, v(2), v(3): W.LineTo D, v(4), v(5)
    Case 2: W.Polyline D, VarPtr(v(0)), 5
    Case 3: W.Rectangle D, v(0), v(1), v(2), v(3)
    Case 4: W.Ellipse D, v(0), v(1), v(2), v(3)
    Case 5: W.RoundRect D, v(0), v(1), v(2), v(3), v(4) \ 3, v(5) \ 3
    Case 6: W.Arc D, v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7)
    Case 7: W.Pie D, v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7)
    Case 8: W.Chord D, v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7)
    Case 9: W.Polygon D, VarPtr(v(0)), 5
    Case 10: c(0) = 3: c(1) = 4: c(2) = 3: PolyPolygon D, VarPtr(v(0)), VarPtr(c(0)), 3
    Case 11: i = R(4): Note "rop " & i: W.BitBlt D, v(0), v(1), v(2) \ 2, v(3) \ 2, 0, 0, 0, Choose(1 + i, &HF00021, &H5A0049, &H42&, &H550009)
    Case 12: W.BitBlt D, v(0), v(1), 30, 20, mSrc, 2, 3, &HCC0020
    Case 13: i = R(3): Note "rop " & i: W.StretchBlt D, v(0), v(1), v(2) \ 2, v(3) \ 2, mSrc, 2, 3, 20, 15, Choose(1 + i, &HCC0020, &H8800C6, &H660046)
    Case 14: W.SetPixel D, v(0), v(1), Col()
    Case 15: StretchDIBits D, v(0), v(1), v(2) \ 2, v(3) \ 2, 2, 3, 20, 15, mBits, VarPtr(mB(0)), 0, &HCC0020
    Case 16: SetDIBitsToDevice D, v(0), v(1), 20, 15, 2, 3, 0, 30, mBits, VarPtr(mB(0)), 0
    Case 17: PolyBezier D, VarPtr(v(0)), 7
    Case 18: W.MoveToEx D, v(6), v(7), 0: PolyBezierTo D, VarPtr(v(0)), 3: PolylineTo D, VarPtr(v(8)), 3
    Case 19
        BeginPath D
        W.MoveToEx D, v(0), v(1), 0: W.LineTo D, v(2), v(3): PolyBezierTo D, VarPtr(v(4)), 3
        If R(2) = 0 Then CloseFigure D: Note "close"
        If R(2) = 0 Then W.Ellipse D, v(10), v(11), v(12), v(13): Note "ellipse"
        If R(2) = 0 Then W.Rectangle D, v(14), v(15), v(16), v(17): Note "rectangle"
        EndPath D
        i = R(3): Note "use " & i
        Select Case i
        Case 0: FillPath D
        Case 1: StrokePath D
        Case 2: StrokeAndFillPath D
        End Select
    Case 20
        W.SaveDC D
        i = R(4)
        If E And i < 2 Then
            i = 1 + R(5): Note "clip path " & i
            W.IntersectClipRect D, 10, 10, 70, 90
            BeginPath D: W.Polygon D, VarPtr(v(0)), 5: EndPath D: SelectClipPath D, i
        ElseIf i = 2 Then
            Note "clip in": W.IntersectClipRect D, v(0), v(1), v(2), v(3)
        Else
            Note "clip out": W.ExcludeClipRect D, v(0), v(1), v(2), v(3)
        End If
        W.Rectangle D, 5, 5, 110, 100
        W.RestoreDC D, -1
    Case 21                                                ' another mapping for one shape
        W.SaveDC D
        W.SetMapMode D, 8
        W.SetWindowExtEx D, 100, 100, 0: W.SetViewportExtEx D, 60 + v(0), 60 + v(1), 0: W.SetViewportOrgEx D, 5, 5, 0
        Note "mapping": Act D, 1 + R(9), E
        W.RestoreDC D, -1
    Case 22                                                ' and turned
        W.SaveDC D
        If E Then
            m(0) = 0.8: m(1) = 0.4: m(2) = -0.4: m(3) = 0.8: m(4) = 30: m(5) = 5
            W.SetGraphicsMode D, 2: W.SetWorldTransform D, VarPtr(m(0))
            Note "turned": Act D, 1 + R(9), E
        End If
        W.RestoreDC D, -1
    End Select
End Sub
Private Sub Record(B() As Byte, ByVal E As Boolean)
    Dim box(0 To 3) As Long, d As LongLong, h As LongLong, i As Long, n As Long, pen(0 To 1) As LongLong, brush(0 To 1) As LongLong, o As Long
    If E Then
        box(2) = 4000: box(3) = 3000
        d = CreateEnhMetaFileW(0, 0, IIf(R(2) = 0, VarPtr(box(0)), 0^), 0)
    Else
        d = CreateMetaFileW(0): W.SetWindowOrgEx d, 0, 0, 0: W.SetWindowExtEx d, 120, 100, 0
    End If
    If R(3) = 0 Then i = 1 + R(16): W.SetROP2 d, i: Note "rop " & i
    If R(3) = 0 Then W.SetBkMode d, 1: Note "clear"
    If R(3) = 0 Then W.SetPolyFillMode d, 2: Note "winding"
    If R(3) = 0 Then i = Col(): W.SetBkColor d, i: Note "back " & Hex$(i)
    If R(2) = 0 Then W.SetStretchBltMode d, 3
    For i = 0 To 1: pen(i) = SomePen(): Next
    brush(0) = W.CreateSolidBrush(Col()): brush(1) = W.CreateHatchBrush(R(6), Col())
    For i = 0 To IIf(mOp > 0, 0, 5)
        W.SelectObject d, pen(i And 1)
        If R(4) > 0 Then n = R(2): W.SelectObject d, brush(n): Note "brush " & n
        o = mOp
        If o = 0 Then o = 1 + R(22)
        If Not E And o >= 17 And o <= 19 Then o = 9
        Act d, o, E
    Next
    W.SelectObject d, W.GetStockObject(7): W.SelectObject d, W.GetStockObject(0)
    If E Then
        h = CloseEnhMetaFile(d): n = GetEnhMetaFileBits(h, 0, 0): ReDim B(0 To n - 1): GetEnhMetaFileBits h, n, VarPtr(B(0)): W.DeleteEnhMetaFile h
    Else
        h = CloseMetaFile(d): n = GetMetaFileBitsEx(h, 0, 0): ReDim B(0 To n - 1): GetMetaFileBitsEx h, n, VarPtr(B(0)): W.DeleteMetaFile h
    End If
    For i = 0 To 1: W.DeleteObject pen(i): W.DeleteObject brush(i): Next
End Sub
Sub Main()
    Dim a() As String, k As Long, first As Long, count As Long, e As Boolean, i As Long, n As Long, b() As Byte, m As LongLong, g As LongLong, p As LongLong, f As Integer
    Dim dw As LongLong, dg As LongLong, bw As LongLong, bg As LongLong, box(0 To 3) As Long, x() As Long, y() As Long, diff As Long, failed As Long, worst As Long, total As LongLong
    Dim r1 As Long, r2 As Long, own As Long, shown As Long, show As Long, mm As Double
    Console.Show
    a = Split(Command & "      ", " ")
    first = Val(a(0)): count = Val(a(1)): e = a(2) <> "w": mOp = Val(a(3)): own = Val(a(4)): show = Val(a(5))
    ReDim x(0 To WD * HT - 1), y(0 To WD * HT - 1)
    mSeed = 5
    mSrc = W.CreateCompatibleDC(0): mB(0) = 40: mB(1) = 40: mB(2) = 30: mB(3) = 1 + 32 * 65536
    W.SelectObject mSrc, W.CreateDIBSection(0, VarPtr(mB(0)), 0, VarPtr(mBits), 0, 0)
    For i = 0 To 1199: x(i) = R(256) + R(256) * 256& + R(256) * 65536: Next
    W.CopyMemory mBits, VarPtr(x(0)), 4800
    MakeDib dw, bw, False: MakeDib dg, bg, True
    For k = first To first + count - 1
        mSeed = k * 7919 + 17: R 2: R 2: mLog = "": i = 0
        If Len(a(2)) > 1 Then
            f = FreeFile: Open a(2) For Binary As #f: ReDim b(0 To LOF(f) - 1): Get #f, , b: Close #f
            e = LCase$(Right$(a(2), 3)) = "emf"
            If Not e Then i = 22
        Else
            Record b, e
        End If
        n = UBound(b) + 1 - i: p = VarPtr(b(i))
        If e Then
            m = W.SetEnhMetaFileBits(n, p): g = Gdi.SetEnhMetaFileBits(n, p)
        Else
            m = W.SetMetaFileBitsEx(n, p): g = Gdi.SetMetaFileBitsEx(n, p)
        End If
        If k = first Then
            f = FreeFile: Open "last.bin" For Output As #f: Close #f
            Open "last.bin" For Binary As #f: Put #f, , b: Close #f
        End If
        box(0) = R(30): box(1) = R(20): box(2) = 60 + R(100): box(3) = 50 + R(70)
        If own = 1 Then
            box(0) = 0: box(1) = 0: box(2) = 120: box(3) = 100
            If e Then                                      ' the frame in pixels
                Dim v(0 To 24) As Long
                W.CopyMemory VarPtr(v(0)), p, 100
                For i = 0 To 3: box(i) = CLng(v(6 + i) / 100# * v(18 + (i And 1)) / v(20 + (i And 1))): Next
            End If
        End If
        For i = 0 To WD * HT - 1: x(i) = &HE0E0E0: Next
        If R(2) = 0 Then For i = 0 To WD * HT - 1: x(i) = R(256) * &H10101: Next
        W.CopyMemory bw, VarPtr(x(0)), WD * HT * 4: W.CopyMemory bg, VarPtr(x(0)), WD * HT * 4
        W.SaveDC dw: Gdi.SaveDC dg
        W.IntersectClipRect dw, 0, 0, 150, 110: Gdi.IntersectClipRect dg, 0, 0, 150, 110
        If e Then
            r1 = W.PlayEnhMetaFile(dw, m, VarPtr(box(0))): r2 = Gdi.PlayEnhMetaFile(dg, g, VarPtr(box(0)))
        Else
            W.SetMapMode dw, 8: W.SetViewportOrgEx dw, box(0), box(1), 0: W.SetViewportExtEx dw, box(2), box(3), 0: r1 = W.PlayMetaFile(dw, m)
            Gdi.SetMapMode dg, 8: Gdi.SetViewportOrgEx dg, box(0), box(1), 0: Gdi.SetViewportExtEx dg, box(2), box(3), 0: r2 = Gdi.PlayMetaFile(dg, g)
        End If
        W.RestoreDC dw, -1: Gdi.RestoreDC dg, -1
        W.GdiFlush
        If e Then W.DeleteEnhMetaFile m: Gdi.DeleteEnhMetaFile g Else W.DeleteMetaFile m: Gdi.DeleteMetaFile g
        W.CopyMemory VarPtr(x(0)), bw, WD * HT * 4: W.CopyMemory VarPtr(y(0)), bg, WD * HT * 4
        diff = 0
        For i = 0 To WD * HT - 1
            If (x(i) And &HFFFFFF) <> (y(i) And &HFFFFFF) Then diff = diff + 1
        Next
        If k = first Then Save "w.bmp", bw: Save "g.bmp", bg
        If diff > 0 Or r1 <> r2 Then
            failed = failed + 1: total = total + diff
            If diff > worst Then worst = diff
            If shown < show Then
                shown = shown + 1
                Console.WriteLine "seed " & k & " differ " & diff & " result " & r1 & " " & r2 & " box " & box(0) & " " & box(1) & " " & box(2) & " " & box(3)
                Console.WriteLine "   " & Left$(mLog, 700)
                mLog = "  ": n = 0
                For i = 0 To WD * HT - 1
                    If (x(i) And &HFFFFFF) <> (y(i) And &HFFFFFF) And n < 6 Then n = n + 1: mLog = mLog & " (" & (i Mod WD) & "," & (HT - 1 - i \ WD) & ") " & Hex$(x(i)) & "/" & Hex$(y(i))
                Next
                Console.WriteLine mLog
            End If
        End If
    Next
    Console.WriteLine a(2) & " op " & mOp & ": failed " & failed & " of " & count & ", most pixels " & worst & ", all " & total
End Sub
