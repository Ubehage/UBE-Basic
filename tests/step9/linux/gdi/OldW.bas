Attribute VB_Name = "OldW"
Option Explicit
' What each function gives for handles that are no longer valid (or 0, or of the wrong kind): one text, the same for Windows and mine.
Private mText As String
Private Sub A(ByVal Name As String, ByVal V As LongLong)
    mText = mText & Name & "=" & V & vbLf
End Sub
Public Function Calls(ByVal D As LongLong, ByVal Good As LongLong, ByVal P As LongLong, ByVal B As LongLong, ByVal M As LongLong, ByVal I As LongLong, ByVal R As LongLong) As String
    Dim q(0 To 7) As Long, z As LongLong, g As LongLong
    z = VarPtr(q(0)): q(2) = 9: q(3) = 9: q(4) = 5: q(5) = 2
    mText = ""
    A "SaveDC", W.SaveDC(D): A "RestoreDC", W.RestoreDC(D, -1): A "SelectObject", W.SelectObject(D, W.GetStockObject(7))
    A "Select pen", W.SelectObject(Good, P): A "Select brush", W.SelectObject(Good, B): A "Select bitmap", W.SelectObject(Good, M)
    A "Select region", W.SelectObject(Good, R): A "Caps", W.GetDeviceCaps(D, 8)
    A "SetTextColor", W.SetTextColor(D, 1): A "SetBkColor", W.SetBkColor(D, 1): A "SetBkMode", W.SetBkMode(D, 1): A "SetROP2", W.SetROP2(D, 1)
    A "SetStretch", W.SetStretchBltMode(D, 1): A "SetPolyFillMode", W.SetPolyFillMode(D, 1): A "SetMapMode", W.SetMapMode(D, 1)
    A "ViewOrg", W.SetViewportOrgEx(D, 1, 1, 0): A "ViewExt", W.SetViewportExtEx(D, 1, 1, 0): A "WinOrg", W.SetWindowOrgEx(D, 1, 1, 0)
    A "WinExt", W.SetWindowExtEx(D, 1, 1, 0): A "BrushOrg", W.SetBrushOrgEx(D, 1, 1, 0): A "LPtoDP", W.LPtoDP(D, z, 1)
    A "MoveToEx", W.MoveToEx(D, 1, 1, 0): A "LineTo", W.LineTo(D, 5, 5): A "Rectangle", W.Rectangle(D, 0, 0, 5, 5): A "RoundRect", W.RoundRect(D, 0, 0, 5, 5, 2, 2)
    A "Ellipse", W.Ellipse(D, 0, 0, 5, 5): A "Arc", W.Arc(D, 0, 0, 5, 5, 1, 1, 4, 4): A "Pie", W.Pie(D, 0, 0, 5, 5, 1, 1, 4, 4)
    A "Polygon", W.Polygon(D, z, 3): A "Polyline", W.Polyline(D, z, 3): A "GetPixel", W.GetPixel(D, 0, 0): A "SetPixel", W.SetPixel(D, 0, 0, 5)
    A "FillRect dc", W.FillRect(D, z, W.GetStockObject(0)): A "FrameRect dc", W.FrameRect(D, z, W.GetStockObject(0)): A "Focus", W.DrawFocusRect(D, z)
    A "DrawEdge", W.DrawEdge(D, z, 5, 15)
    A "BitBlt dc", W.BitBlt(D, 0, 0, 4, 4, Good, 0, 0, &HCC0020): A "BitBlt src", W.BitBlt(Good, 0, 0, 4, 4, D, 0, 0, &HCC0020)
    A "PatBlt dc", W.BitBlt(D, 0, 0, 4, 4, 0, 0, 0, &HF00021)
    A "StretchBlt dc", W.StretchBlt(D, 0, 0, 4, 4, Good, 0, 0, 2, 2, &HCC0020): A "StretchBlt src", W.StretchBlt(Good, 0, 0, 4, 4, D, 0, 0, 2, 2, &HCC0020)
    A "Alpha dc", W.GdiAlphaBlend(D, 0, 0, 4, 4, Good, 0, 0, 4, 4, &HFF0000): A "Alpha src", W.GdiAlphaBlend(Good, 0, 0, 4, 4, D, 0, 0, 4, 4, &HFF0000)
    A "Clip", W.IntersectClipRect(D, 0, 0, 5, 5): A "Icon dc", W.DrawIconEx(D, 0, 0, I, 0, 0, 0, 0, 3): A "Icon", W.DrawIconEx(Good, 0, 0, I, 0, 0, 0, 0, 3)
    g = W.CreateRectRgn(0, 0, 5, 5)
    A "Combine dest", W.CombineRgn(R, g, g, 1): A "Combine 1", W.CombineRgn(g, R, g, 1): A "Combine 2", W.CombineRgn(g, g, R, 1): A "Combine copy", W.CombineRgn(g, R, 0, 5)
    A "Delete region", W.DeleteObject(g)
    A "Pattern", Abs(W.CreatePatternBrush(M) <> 0)
    A "Compatible", Abs(W.CreateCompatibleDC(D) <> 0)
    A "Delete pen", W.DeleteObject(P): A "Delete brush", W.DeleteObject(B): A "Delete bitmap", W.DeleteObject(M): A "Delete region", W.DeleteObject(R)
    A "Delete icon", W.DestroyIcon(I): A "DeleteDC", W.DeleteDC(D)
    Calls = mText
End Function
' How: 0 old handles, 1 zeros, 2 handles of other kinds, 3 deleted while selected, then the context goes
Public Function Run(ByVal How As Long) As String
    Dim dc As LongLong, good As LongLong, p As LongLong, b As LongLong, m As LongLong, i As LongLong, r As LongLong, k As Long, x(0 To 9999) As Byte, map As LongLong, h(0 To 9) As Long
    good = W.CreateCompatibleDC(0): map = W.CreateBitmap(20, 20, 1, 32, 0): W.SelectObject good, map
    If How = 1 Then Run = Calls(0, good, 0, 0, 0, 0, 0): Exit Function
    dc = W.CreateCompatibleDC(0): p = W.CreatePen(0, 1, 255): b = W.CreateSolidBrush(255): m = W.CreateBitmap(8, 8, 1, 32, 0): r = W.CreateRectRgn(0, 0, 9, 9)
    h(0) = 40: h(1) = 16: h(2) = 32: h(3) = 1 + 32 * 65536: W.CopyMemory VarPtr(x(0)), VarPtr(h(0)), 40
    i = W.CreateIconFromResourceEx(VarPtr(x(0)), 40 + 1024 + 64, 1, &H30000, 16, 16, 0)
    If i = 0 Then Run = "no icon": Exit Function
    If How = 2 Then Run = Calls(p, good, dc, r, i, m, b): Exit Function
    If How = 3 Then W.SelectObject dc, p: W.SelectObject dc, b: W.SelectObject dc, m: W.SelectObject dc, r
    Run = W.DeleteObject(p) & W.DeleteObject(b) & W.DeleteObject(r) & W.DestroyIcon(i)
    If How = 3 Then Run = Run & W.Rectangle(dc, 1, 1, 6, 6) & " " & Hex$(W.GetPixel(dc, 1, 1)) & " " & Hex$(W.GetPixel(dc, 3, 3)) & " "
    Run = Run & W.DeleteDC(dc) & W.DeleteObject(m) & vbLf & Calls(dc, good, p, b, m, i, r)
End Function
