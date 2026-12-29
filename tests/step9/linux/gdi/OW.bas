Attribute VB_Name = "OW"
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
    Dc = W.CreateCompatibleDC(0)
    Dib = W.CreateDIBSection(0, VarPtr(b(0)), 0, VarPtr(Bits), 0, 0)
    Old = W.SelectObject(Dc, Dib)
End Sub

Public Sub Setup(V() As Long, ByVal W0 As Long, ByVal H0 As Long, ByVal Depth As Long, ByVal SrcDepth As Long, Tab() As Long, ByVal MonoBits As LongLong)
    Dim b(0 To 3) As Long
    MakeDib Dc, mDib, Bits, mOld1, W0, H0, Depth, Tab
    MakeDib mSrc, mSrcDib, mSrcBits, mOld2, 40, 30, SrcDepth, Tab
    mMono = W.CreateCompatibleDC(0)
    mMonoBmp = W.CreateBitmap(48, 30, 1, 1, MonoBits)
    mOld3 = W.SelectObject(mMono, mMonoBmp)
    W.SetROP2 Dc, V(0)
    W.SetBkMode Dc, V(1)
    W.SetTextColor Dc, V(2)
    W.SetBkColor Dc, V(3)
    W.SetStretchBltMode Dc, V(4)
    W.SetPolyFillMode Dc, V(5)
    Select Case V(6)
    Case 1: W.SetViewportOrgEx Dc, V(7), V(8), 0
    Case 2: W.SetMapMode Dc, 8: W.SetViewportOrgEx Dc, V(7), V(8), 0: W.SetWindowExtEx Dc, V(9), V(10), 0: W.SetViewportExtEx Dc, V(11), V(12), 0
    End Select
    W.SetBrushOrgEx Dc, V(13), V(14), 0
    mPen = W.CreatePen(V(15), V(16), V(17))
    Select Case V(18)
    Case 0: mBrush = W.CreateSolidBrush(V(19))
    Case 1: mBrush = W.CreateHatchBrush(V(20), V(19))
    Case 2: mPat = W.CreateBitmap(8, 8, 1, 1, MonoBits): mBrush = W.CreatePatternBrush(mPat): W.DeleteObject mPat
    Case 3: mBrush = W.CreatePatternBrush(mSrcDib)
    Case 4: mBrush = W.GetStockObject(5)
    End Select
    mOldPen = W.SelectObject(Dc, mPen): mOldBrush = W.SelectObject(Dc, mBrush)
    If V(21) = 1 Then W.IntersectClipRect Dc, V(22), V(23), V(24), V(25)
    If V(21) = 2 Then
        Dim r As LongLong, s As LongLong
        r = W.CreateRectRgn(V(22), V(23), V(24), V(25)): s = W.CreateRectRgn(V(26), V(27), V(28), V(29))
        W.CombineRgn r, r, s, V(30)
        W.SelectObject Dc, r
        W.DeleteObject r: W.DeleteObject s
    End If
    W.SetTextColor mSrc, V(3): W.SetBkColor mSrc, V(31): W.SetBkColor mMono, V(31)
End Sub

Public Property Get SrcBits() As LongLong
    SrcBits = mSrcBits
End Property

Public Sub Done()
    W.SelectObject Dc, mOldPen: W.SelectObject Dc, mOldBrush: W.SelectObject Dc, mOld1
    W.SelectObject mSrc, mOld2: W.SelectObject mMono, mOld3
    W.DeleteObject mPen: W.DeleteObject mBrush: W.DeleteObject mDib: W.DeleteObject mSrcDib: W.DeleteObject mMonoBmp
    W.DeleteDC Dc: W.DeleteDC mSrc: W.DeleteDC mMono
End Sub

Public Function Act(ByVal Op As Long, V() As Long) As Long
    Dim p As LongLong
    p = VarPtr(V(0))
    Select Case Op
    Case 1: W.MoveToEx Dc, V(0), V(1), 0: W.LineTo Dc, V(2), V(3): W.LineTo Dc, V(4), V(5)
    Case 2: W.Polyline Dc, p, 2 + V(20)
    Case 3: W.Rectangle Dc, V(0), V(1), V(2), V(3)
    Case 4: W.Ellipse Dc, V(0), V(1), V(2), V(3)
    Case 5: W.RoundRect Dc, V(0), V(1), V(2), V(3), V(21), V(22)
    Case 6: W.Arc Dc, V(0), V(1), V(2), V(3), V(4), V(5), V(6), V(7)
    Case 7: W.Pie Dc, V(0), V(1), V(2), V(3), V(4), V(5), V(6), V(7)
    Case 8: W.Chord Dc, V(0), V(1), V(2), V(3), V(4), V(5), V(6), V(7)
    Case 9: W.Polygon Dc, p, 2 + V(20)
    Case 10: Act = W.FillRect(Dc, p, mBrush)
    Case 11: Act = W.FrameRect(Dc, p, mBrush)
    Case 12: Act = W.DrawFocusRect(Dc, p)
    Case 13: Act = W.DrawEdge(Dc, p, V(23), V(24)) + V(0) * 100 + V(1) * 1000 + V(2) * 7 + V(3) * 10000
    Case 14: Act = W.BitBlt(Dc, V(0), V(1), V(25), V(26), 0, 0, 0, V(29))
    Case 15: Act = W.BitBlt(Dc, V(0), V(1), V(25), V(26), mSrc, V(27), V(28), V(30))
    Case 16: Act = W.BitBlt(Dc, V(0), V(1), V(25), V(26), mMono, V(27), V(28), V(30))
    Case 17: Act = W.StretchBlt(Dc, V(0), V(1), V(25), V(26), mSrc, V(27), V(28), V(31), V(32), V(30))
    Case 18: Act = W.StretchBlt(Dc, V(0), V(1), V(25), V(26), mMono, V(27), V(28), V(31), V(32), V(30))
    Case 19: Act = W.GdiAlphaBlend(Dc, V(0), V(1), Abs(V(25)), Abs(V(26)), mSrc, V(33), V(34), V(35), V(36), V(37))
    Case 20: Act = W.BitBlt(Dc, V(0), V(1), V(25), V(26), Dc, V(2), V(3), V(30))
    Case 21: Act = W.StretchBlt(Dc, V(0), V(1), V(25), V(26), Dc, V(27), V(28), V(31), V(32), V(30))
    Case 22: Act = W.GetPixel(Dc, V(0), V(1))
    Case 23: W.SetPixel Dc, V(0), V(1), V(38): W.SetPixel Dc, V(4), V(5), V(38)
    Case 24: Act = W.BitBlt(mMono, V(0) \ 4, V(1) \ 4, V(25), V(26), Dc, V(2), V(3), V(30)): Act = Act + W.BitBlt(Dc, V(4), V(5), 48, 30, mMono, 0, 0, &HCC0020)
    End Select
    W.GdiFlush
End Function
