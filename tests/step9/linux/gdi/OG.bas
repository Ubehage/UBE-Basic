Attribute VB_Name = "OG"
Option Explicit
Public Dc As LongLong, Bits As LongLong
Private mDib As LongLong, mSrc As LongLong, mSrcDib As LongLong, mSrcBits As LongLong, mMono As LongLong, mMonoBmp As LongLong
Private mPen As LongLong, mBrush As LongLong, mPat As LongLong, mOldPen As LongLong, mOldBrush As LongLong
Private mOld1 As LongLong, mOld2 As LongLong, mOld3 As LongLong

Public Sub MakeDib(ByRef Dc As LongLong, ByRef Dib As LongLong, ByRef Bits As LongLong, ByRef Old As LongLong, ByVal W0 As Long, ByVal H0 As Long, ByVal Depth As Long, Tab() As Long)
    Dim b(0 To 300) As Long, i As Long
    b(0) = 40: b(1) = W0: b(2) = H0: b(3) = 1 + Depth * 65536
    If Depth <= 8 Then
        For i = 0 To 2 ^ Depth - 1: b(10 + i) = Tab(i): Next
    End If
    Dc = Gdi.CreateCompatibleDC(0)
    Dib = Gdi.CreateDIBSection(0, VarPtr(b(0)), 0, VarPtr(Bits), 0, 0)
    Old = Gdi.SelectObject(Dc, Dib)
End Sub

Public Sub Setup(V() As Long, ByVal W0 As Long, ByVal H0 As Long, ByVal Depth As Long, ByVal SrcDepth As Long, Tab() As Long, ByVal MonoBits As LongLong)
    Dim b(0 To 3) As Long
    MakeDib Dc, mDib, Bits, mOld1, W0, H0, Depth, Tab
    MakeDib mSrc, mSrcDib, mSrcBits, mOld2, 40, 30, SrcDepth, Tab
    mMono = Gdi.CreateCompatibleDC(0)
    mMonoBmp = Gdi.CreateBitmap(48, 30, 1, 1, MonoBits)
    mOld3 = Gdi.SelectObject(mMono, mMonoBmp)
    Gdi.SetROP2 Dc, V(0)
    Gdi.SetBkMode Dc, V(1)
    Gdi.SetTextColor Dc, V(2)
    Gdi.SetBkColor Dc, V(3)
    Gdi.SetStretchBltMode Dc, V(4)
    Gdi.SetPolyFillMode Dc, V(5)
    Select Case V(6)
    Case 1: Gdi.SetViewportOrgEx Dc, V(7), V(8), 0
    Case 2: Gdi.SetMapMode Dc, 8: Gdi.SetViewportOrgEx Dc, V(7), V(8), 0: Gdi.SetWindowExtEx Dc, V(9), V(10), 0: Gdi.SetViewportExtEx Dc, V(11), V(12), 0
    End Select
    Gdi.SetBrushOrgEx Dc, V(13), V(14), 0
    mPen = Gdi.CreatePen(V(15), V(16), V(17))
    Select Case V(18)
    Case 0: mBrush = Gdi.CreateSolidBrush(V(19))
    Case 1: mBrush = Gdi.CreateHatchBrush(V(20), V(19))
    Case 2: mPat = Gdi.CreateBitmap(8, 8, 1, 1, MonoBits): mBrush = Gdi.CreatePatternBrush(mPat): Gdi.DeleteObject mPat
    Case 3: mBrush = Gdi.CreatePatternBrush(mSrcDib)
    Case 4: mBrush = Gdi.GetStockObject(5)
    End Select
    mOldPen = Gdi.SelectObject(Dc, mPen): mOldBrush = Gdi.SelectObject(Dc, mBrush)
    If V(21) = 1 Then Gdi.IntersectClipRect Dc, V(22), V(23), V(24), V(25)
    If V(21) = 2 Then
        Dim r As LongLong, s As LongLong
        r = Gdi.CreateRectRgn(V(22), V(23), V(24), V(25)): s = Gdi.CreateRectRgn(V(26), V(27), V(28), V(29))
        Gdi.CombineRgn r, r, s, V(30)
        Gdi.SelectObject Dc, r
        Gdi.DeleteObject r: Gdi.DeleteObject s
    End If
    Gdi.SetTextColor mSrc, V(3): Gdi.SetBkColor mSrc, V(31): Gdi.SetBkColor mMono, V(31)
End Sub

Public Property Get SrcBits() As LongLong
    SrcBits = mSrcBits
End Property

Public Sub Done()
    Gdi.SelectObject Dc, mOldPen: Gdi.SelectObject Dc, mOldBrush: Gdi.SelectObject Dc, mOld1
    Gdi.SelectObject mSrc, mOld2: Gdi.SelectObject mMono, mOld3
    Gdi.DeleteObject mPen: Gdi.DeleteObject mBrush: Gdi.DeleteObject mDib: Gdi.DeleteObject mSrcDib: Gdi.DeleteObject mMonoBmp
    Gdi.DeleteDC Dc: Gdi.DeleteDC mSrc: Gdi.DeleteDC mMono
End Sub

Public Function Act(ByVal Op As Long, V() As Long) As Long
    Dim p As LongLong
    p = VarPtr(V(0))
    Select Case Op
    Case 1: Gdi.MoveToEx Dc, V(0), V(1), 0: Gdi.LineTo Dc, V(2), V(3): Gdi.LineTo Dc, V(4), V(5)
    Case 2: Gdi.Polyline Dc, p, 2 + V(20)
    Case 3: Gdi.Rectangle Dc, V(0), V(1), V(2), V(3)
    Case 4: Gdi.Ellipse Dc, V(0), V(1), V(2), V(3)
    Case 5: Gdi.RoundRect Dc, V(0), V(1), V(2), V(3), V(21), V(22)
    Case 6: Gdi.Arc Dc, V(0), V(1), V(2), V(3), V(4), V(5), V(6), V(7)
    Case 7: Gdi.Pie Dc, V(0), V(1), V(2), V(3), V(4), V(5), V(6), V(7)
    Case 8: Gdi.Chord Dc, V(0), V(1), V(2), V(3), V(4), V(5), V(6), V(7)
    Case 9: Gdi.Polygon Dc, p, 2 + V(20)
    Case 10: Act = Gdi.FillRect(Dc, p, mBrush)
    Case 11: Act = Gdi.FrameRect(Dc, p, mBrush)
    Case 12: Act = Gdi.DrawFocusRect(Dc, p)
    Case 13: Act = Gdi.DrawEdge(Dc, p, V(23), V(24)) + V(0) * 100 + V(1) * 1000 + V(2) * 7 + V(3) * 10000
    Case 14: Act = Gdi.BitBlt(Dc, V(0), V(1), V(25), V(26), 0, 0, 0, V(29))
    Case 15: Act = Gdi.BitBlt(Dc, V(0), V(1), V(25), V(26), mSrc, V(27), V(28), V(30))
    Case 16: Act = Gdi.BitBlt(Dc, V(0), V(1), V(25), V(26), mMono, V(27), V(28), V(30))
    Case 17: Act = Gdi.StretchBlt(Dc, V(0), V(1), V(25), V(26), mSrc, V(27), V(28), V(31), V(32), V(30))
    Case 18: Act = Gdi.StretchBlt(Dc, V(0), V(1), V(25), V(26), mMono, V(27), V(28), V(31), V(32), V(30))
    Case 19: Act = Gdi.GdiAlphaBlend(Dc, V(0), V(1), Abs(V(25)), Abs(V(26)), mSrc, V(33), V(34), V(35), V(36), V(37))
    Case 20: Act = Gdi.BitBlt(Dc, V(0), V(1), V(25), V(26), Dc, V(2), V(3), V(30))
    Case 21: Act = Gdi.StretchBlt(Dc, V(0), V(1), V(25), V(26), Dc, V(27), V(28), V(31), V(32), V(30))
    Case 22: Act = Gdi.GetPixel(Dc, V(0), V(1))
    Case 23: Gdi.SetPixel Dc, V(0), V(1), V(38): Gdi.SetPixel Dc, V(4), V(5), V(38)
    Case 24: Act = Gdi.BitBlt(mMono, V(0) \ 4, V(1) \ 4, V(25), V(26), Dc, V(2), V(3), V(30)): Act = Act + Gdi.BitBlt(Dc, V(4), V(5), 48, 30, mMono, 0, 0, &HCC0020)
    End Select
    Gdi.GdiFlush
End Function
