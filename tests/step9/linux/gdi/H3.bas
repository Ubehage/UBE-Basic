Attribute VB_Name = "H3"
Option Explicit
' 6 threads that draw the same pictures into bitmaps of their own with shared pens, brushes and icon: each must be as one thread alone draws it
Private Const PICTURES As Long = 200
Private mRight(0 To 199) As LongLong
Private mPens(0 To 11) As LongLong
Private mBrushes(0 To 11) As LongLong
Private mIcon As LongLong
Private mWrong(0 To 5) As Long
Private mCount(0 To 5) As Long
Private mAlive(0 To 5) As Long
Private mMeta(0 To 1) As LongLong
Private mStop As Long
Private mOld As LongLong                  ' a handle that threads make and free while others use it

Private Function Picture(ByVal Seed As Long, Optional ByVal Save As String) As LongLong
    Dim s As LongLong, k As Long, dc As LongLong, map As LongLong, bits As LongLong, h(0 To 10) As Long, q(0 To 11) As Long, src As LongLong, m2 As LongLong, r1 As LongLong, r2 As LongLong, i As Long, p(0 To 4095) As Long, sum As LongLong, g As LongLong, c As Long
    s = Seed * 7919^ + 12345
    dc = Gdi.CreateCompatibleDC(0): src = Gdi.CreateCompatibleDC(0)
    h(0) = 40: h(1) = 64: h(2) = 64: h(3) = 1 + 32 * 65536
    map = Gdi.CreateDIBSection(0, VarPtr(h(0)), 0, VarPtr(bits), 0, 0): Gdi.SelectObject dc, map
    m2 = Gdi.CreateBitmap(24, 24, 1, IIf(Seed Mod 2 = 0, 32, 1), 0): Gdi.SelectObject src, m2
    Gdi.BitBlt src, 0, 0, 24, 24, 0, 0, 0, &HFF0062
    For k = 1 To 60
        For i = 0 To 11
            s = (s * 1103515245^ + 12345) And &H7FFFFFFF^: q(i) = (s \ 65536) Mod 80 - 8
        Next
        s = (s * 1103515245^ + 12345) And &H7FFFFFFF^: c = s \ 65536
        Gdi.SelectObject dc, mPens(c Mod 12): Gdi.SelectObject dc, mBrushes((c \ 12) Mod 12): Gdi.SetBkMode dc, 1 + (c And 1): Gdi.SetROP2 dc, IIf(c Mod 5 = 0, 7, 13)
        Select Case (c \ 7) Mod 18
        Case 16: q(2) = q(0) + 60: q(3) = q(1) + 50: Gdi.PlayEnhMetaFile dc, mMeta(0), VarPtr(q(0))
        Case 17: Gdi.SaveDC dc: Gdi.SetMapMode dc, 8: Gdi.SetViewportOrgEx dc, q(0) \ 4, 0, 0: Gdi.SetViewportExtEx dc, 60, 50, 0: Gdi.PlayMetaFile dc, mMeta(1): Gdi.RestoreDC dc, -1
        Case 0: Gdi.MoveToEx dc, q(0), q(1), 0: Gdi.LineTo dc, q(2), q(3)
        Case 1: Gdi.Ellipse dc, q(0), q(1), q(2), q(3)
        Case 2: Gdi.Rectangle dc, q(0), q(1), q(2), q(3)
        Case 3: Gdi.RoundRect dc, q(0), q(1), q(2), q(3), 9, 14
        Case 4: Gdi.Pie dc, q(0), q(1), q(2), q(3), q(4), q(5), q(6), q(7)
        Case 5: Gdi.Polygon dc, VarPtr(q(0)), 5
        Case 6
            r1 = Gdi.CreateRectRgn(q(0), q(1), q(2), q(3)): r2 = Gdi.CreateRectRgn(q(4), q(5), q(6), q(7))
            Gdi.CombineRgn r1, r1, r2, 2 + c Mod 3: Gdi.SelectClipRgn dc, r1: Gdi.DeleteObject r1: Gdi.DeleteObject r2
        Case 7: Gdi.SelectClipRgn dc, 0
        Case 8: Gdi.BitBlt dc, q(0), q(1), 24, 24, src, 0, 0, &HCC0020
        Case 9: Gdi.StretchBlt dc, q(0), q(1), q(2), q(3), src, 0, 0, 24, 24, &H660046
        Case 10: Gdi.DrawIconEx dc, q(0), q(1), mIcon, q(2) \ 2 + 10, 20, 0, 0, 3
        Case 11: Gdi.FillRect dc, VarPtr(q(0)), Gdi.GetSysColorBrush(c Mod 25)
        Case 12: Gdi.DrawEdge dc, VarPtr(q(0)), 5, 15: Gdi.DrawFocusRect dc, VarPtr(q(4))
        Case 13: Gdi.SelectObject src, mPens(c Mod 12): Gdi.LineTo src, (q(0) + 8) \ 4, (q(1) + 8) \ 4
        Case 14: g = Gdi.CreatePen(c Mod 7, c Mod 9, c * 77): Gdi.SelectObject dc, g: Gdi.DeleteObject g: Gdi.Arc dc, q(0), q(1), q(2), q(3), q(4), q(5), q(6), q(7)
        Case 15: Gdi.SaveDC dc: Gdi.SetViewportOrgEx dc, q(0) \ 4, q(1) \ 4, 0: Gdi.Rectangle dc, q(2), q(3), q(4), q(5): Gdi.RestoreDC dc, -1
        End Select
        If (k And 15) = 0 Then Gdi.SelectObject src, mOld: Gdi.DeleteObject mOld
    Next
    W.CopyMemory VarPtr(p(0)), bits, 16384
    For i = 0 To 4095: sum = ((sum And &HFFFFFFFFFFFF^) * 31 + (p(i) And &HFFFFFF)): Next
    If Save <> "" Then SaveBmp Save, p
    Gdi.DeleteDC dc: Gdi.DeleteDC src: Gdi.DeleteObject map: Gdi.DeleteObject m2
    Picture = sum
End Function

Private Sub SaveBmp(ByVal Name As String, P() As Long)
    Dim h(0 To 12) As Long, m As Integer
    m = 19778: h(0) = 54 + 16384: h(2) = 54: h(3) = 40: h(4) = 64: h(5) = 64: h(6) = 1 + 32 * 65536
    Open Name For Binary As #1: Put #1, , m: Put #1, , h: Put #1, , P: Close #1
End Sub

Private Sub Worker(ByVal N As Long)
    Dim k As Long, h As LongLong
    k = N * 33
    Do While mStop = 0
        k = (k + 1) Mod PICTURES
        If Picture(k) <> mRight(k) Then mWrong(N) = mWrong(N) + 1
        mCount(N) = mCount(N) + 1
        h = Gdi.CreatePen(0, 1, k): mOld = h
    Loop
    mAlive(N) = 0
End Sub

Sub Main()
    Dim i As Long, x(0 To 9999) As Byte, h(0 To 9) As Long, t As Double, d As Long, wrong As Long, count As Long, bmp As LongLong, r As Long, y As Double
    Console.Show
    For i = 0 To 11
        mPens(i) = Gdi.CreatePen(IIf(i < 5, i, IIf(i = 11, 6, 0)), IIf(i < 5, 1, i - 4), i * 1234567 And &HFFFFFF)
        Select Case i
        Case 0 To 3: mBrushes(i) = Gdi.CreateSolidBrush(i * 7654321 And &HFFFFFF)
        Case 4 To 9: mBrushes(i) = Gdi.CreateHatchBrush(i - 4, i * 54321)
        Case 10: mBrushes(i) = Gdi.GetStockObject(5)
        Case 11: bmp = Gdi.CreateBitmap(8, 8, 1, 1, VarPtr(mRight(0))): mBrushes(i) = Gdi.CreatePatternBrush(bmp)
        End Select
    Next
    For i = 40 To 9999: x(i) = (i * 37&) Mod 251: Next
    h(0) = 40: h(1) = 16: h(2) = 32: h(3) = 1 + 32 * 65536: W.CopyMemory VarPtr(x(0)), VarPtr(h(0)), 40
    mIcon = Gdi.CreateIconFromResourceEx(VarPtr(x(0)), 40 + 1024 + 64, 1, &H30000, 16, 16, 0)
    Dim b() As Byte
    Open "f1.emf" For Binary As #1: ReDim b(0 To LOF(1) - 1): Get #1, , b: Close #1: mMeta(0) = Gdi.SetEnhMetaFileBits(UBound(b) + 1, VarPtr(b(0)))
    Open "f4.wmf" For Binary As #1: ReDim b(0 To LOF(1) - 1): Get #1, , b: Close #1: mMeta(1) = Gdi.SetMetaFileBitsEx(UBound(b) + 1, VarPtr(b(0)))
    If mMeta(0) = 0 Or mMeta(1) = 0 Then Console.WriteLine "no metafiles": End
    ' (the system brushes and stock objects are first made by the threads: twice as much to go wrong)
    If Val(Command) = 0 Then For i = 0 To PICTURES - 1: mRight(i) = Picture(i): Next
    If Command = "look" Then
        For i = 0 To 5: mRight(0) = Picture(i * 7 + 1, "look" & i & ".bmp"): Next
        Exit Sub
    End If
    For r = 1 To 2
        mStop = 0: t = Timer
        For i = 0 To IIf(r = 1, 0, 5): mWrong(i) = 0: mCount(i) = 0: mAlive(i) = 1: CallNew Worker(i): Next
        Do While Timer - t < IIf(r = 1, 2, 10): W.PeekMessageW VarPtr(x(0)), 0, 0, 0, 0: Loop
        y = Timer - t: mStop = 1
        Do: d = 0: For i = 0 To 5: d = d + mAlive(i): Next: Loop While d > 0
        wrong = 0: count = 0: For i = 0 To 5: wrong = wrong + mWrong(i): count = count + mCount(i): Next
        Console.WriteLine IIf(r = 1, "1 thread: ", "6 threads: ") & count & " pictures of 60 calls, wrong " & wrong & ", " & Format$(count * 60 / y / 1000, "0") & " thousand calls a second"
    Next
    d = 0: For i = 0 To PICTURES - 1: If Picture(i) <> mRight(i) Then d = d + 1
    Next
    Console.WriteLine "after it, one alone: wrong " & d
End Sub
