Attribute VB_Name = "OldG"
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
    A "SaveDC", Gdi.SaveDC(D): A "RestoreDC", Gdi.RestoreDC(D, -1): A "SelectObject", Gdi.SelectObject(D, Gdi.GetStockObject(7))
    A "Select pen", Gdi.SelectObject(Good, P): A "Select brush", Gdi.SelectObject(Good, B): A "Select bitmap", Gdi.SelectObject(Good, M)
    A "Select region", Gdi.SelectObject(Good, R): A "Caps", Gdi.GetDeviceCaps(D, 8)
    A "SetTextColor", Gdi.SetTextColor(D, 1): A "SetBkColor", Gdi.SetBkColor(D, 1): A "SetBkMode", Gdi.SetBkMode(D, 1): A "SetROP2", Gdi.SetROP2(D, 1)
    A "SetStretch", Gdi.SetStretchBltMode(D, 1): A "SetPolyFillMode", Gdi.SetPolyFillMode(D, 1): A "SetMapMode", Gdi.SetMapMode(D, 1)
    A "ViewOrg", Gdi.SetViewportOrgEx(D, 1, 1, 0): A "ViewExt", Gdi.SetViewportExtEx(D, 1, 1, 0): A "WinOrg", Gdi.SetWindowOrgEx(D, 1, 1, 0)
    A "WinExt", Gdi.SetWindowExtEx(D, 1, 1, 0): A "BrushOrg", Gdi.SetBrushOrgEx(D, 1, 1, 0): A "LPtoDP", Gdi.LPtoDP(D, z, 1)
    A "MoveToEx", Gdi.MoveToEx(D, 1, 1, 0): A "LineTo", Gdi.LineTo(D, 5, 5): A "Rectangle", Gdi.Rectangle(D, 0, 0, 5, 5): A "RoundRect", Gdi.RoundRect(D, 0, 0, 5, 5, 2, 2)
    A "Ellipse", Gdi.Ellipse(D, 0, 0, 5, 5): A "Arc", Gdi.Arc(D, 0, 0, 5, 5, 1, 1, 4, 4): A "Pie", Gdi.Pie(D, 0, 0, 5, 5, 1, 1, 4, 4)
    A "Polygon", Gdi.Polygon(D, z, 3): A "Polyline", Gdi.Polyline(D, z, 3): A "GetPixel", Gdi.GetPixel(D, 0, 0): A "SetPixel", Gdi.SetPixel(D, 0, 0, 5)
    A "FillRect dc", Gdi.FillRect(D, z, Gdi.GetStockObject(0)): A "FrameRect dc", Gdi.FrameRect(D, z, Gdi.GetStockObject(0)): A "Focus", Gdi.DrawFocusRect(D, z)
    A "DrawEdge", Gdi.DrawEdge(D, z, 5, 15)
    A "BitBlt dc", Gdi.BitBlt(D, 0, 0, 4, 4, Good, 0, 0, &HCC0020): A "BitBlt src", Gdi.BitBlt(Good, 0, 0, 4, 4, D, 0, 0, &HCC0020)
    A "PatBlt dc", Gdi.BitBlt(D, 0, 0, 4, 4, 0, 0, 0, &HF00021)
    A "StretchBlt dc", Gdi.StretchBlt(D, 0, 0, 4, 4, Good, 0, 0, 2, 2, &HCC0020): A "StretchBlt src", Gdi.StretchBlt(Good, 0, 0, 4, 4, D, 0, 0, 2, 2, &HCC0020)
    A "Alpha dc", Gdi.GdiAlphaBlend(D, 0, 0, 4, 4, Good, 0, 0, 4, 4, &HFF0000): A "Alpha src", Gdi.GdiAlphaBlend(Good, 0, 0, 4, 4, D, 0, 0, 4, 4, &HFF0000)
    A "Clip", Gdi.IntersectClipRect(D, 0, 0, 5, 5): A "Icon dc", Gdi.DrawIconEx(D, 0, 0, I, 0, 0, 0, 0, 3): A "Icon", Gdi.DrawIconEx(Good, 0, 0, I, 0, 0, 0, 0, 3)
    g = Gdi.CreateRectRgn(0, 0, 5, 5)
    A "Combine dest", Gdi.CombineRgn(R, g, g, 1): A "Combine 1", Gdi.CombineRgn(g, R, g, 1): A "Combine 2", Gdi.CombineRgn(g, g, R, 1): A "Combine copy", Gdi.CombineRgn(g, R, 0, 5)
    A "Delete region", Gdi.DeleteObject(g)
    A "Pattern", Abs(Gdi.CreatePatternBrush(M) <> 0)
    A "Compatible", Abs(Gdi.CreateCompatibleDC(D) <> 0)
    A "Delete pen", Gdi.DeleteObject(P): A "Delete brush", Gdi.DeleteObject(B): A "Delete bitmap", Gdi.DeleteObject(M): A "Delete region", Gdi.DeleteObject(R)
    A "Delete icon", Gdi.DestroyIcon(I): A "DeleteDC", Gdi.DeleteDC(D)
    Calls = mText
End Function
' How: 0 old handles, 1 zeros, 2 handles of other kinds, 3 deleted while selected, then the context goes
Public Function Run(ByVal How As Long) As String
    Dim dc As LongLong, good As LongLong, p As LongLong, b As LongLong, m As LongLong, i As LongLong, r As LongLong, k As Long, x(0 To 9999) As Byte, map As LongLong, h(0 To 9) As Long
    good = Gdi.CreateCompatibleDC(0): map = Gdi.CreateBitmap(20, 20, 1, 32, 0): Gdi.SelectObject good, map
    If How = 1 Then Run = Calls(0, good, 0, 0, 0, 0, 0): Exit Function
    dc = Gdi.CreateCompatibleDC(0): p = Gdi.CreatePen(0, 1, 255): b = Gdi.CreateSolidBrush(255): m = Gdi.CreateBitmap(8, 8, 1, 32, 0): r = Gdi.CreateRectRgn(0, 0, 9, 9)
    h(0) = 40: h(1) = 16: h(2) = 32: h(3) = 1 + 32 * 65536: W.CopyMemory VarPtr(x(0)), VarPtr(h(0)), 40
    i = Gdi.CreateIconFromResourceEx(VarPtr(x(0)), 40 + 1024 + 64, 1, &H30000, 16, 16, 0)
    If i = 0 Then Run = "no icon": Exit Function
    If How = 2 Then Run = Calls(p, good, dc, r, i, m, b): Exit Function
    If How = 3 Then Gdi.SelectObject dc, p: Gdi.SelectObject dc, b: Gdi.SelectObject dc, m: Gdi.SelectObject dc, r
    Run = Gdi.DeleteObject(p) & Gdi.DeleteObject(b) & Gdi.DeleteObject(r) & Gdi.DestroyIcon(i)
    If How = 3 Then Run = Run & Gdi.Rectangle(dc, 1, 1, 6, 6) & " " & Hex$(Gdi.GetPixel(dc, 1, 1)) & " " & Hex$(Gdi.GetPixel(dc, 3, 3)) & " "
    Run = Run & Gdi.DeleteDC(dc) & Gdi.DeleteObject(m) & vbLf & Calls(dc, good, p, b, m, i, r)
End Function
