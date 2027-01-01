Attribute VB_Name = "GtkPictures"
' Pictures of UBE as GTK's textures: what is drawn with the Canvas, and what a StdPicture shows.
Option Explicit

' GDK's name of a MousePointer from 1 to 15.
Public Function PointerName(ByVal Pointer As Long) As String
    Select Case Pointer
    Case 2: PointerName = "crosshair"
    Case 3: PointerName = "text"
    Case 5, 15: PointerName = "all-scroll"
    Case 6: PointerName = "nesw-resize"
    Case 7: PointerName = "ns-resize"
    Case 8: PointerName = "nwse-resize"
    Case 9: PointerName = "ew-resize"
    Case 10: PointerName = "n-resize"
    Case 11: PointerName = "wait"
    Case 12: PointerName = "not-allowed"
    Case 13: PointerName = "progress"
    Case 14: PointerName = "help"
    Case Else: PointerName = "default"
    End Select
End Function

Private mIcons(1 To 7) As LongLong

' The bits of a new bitmap of 32 bits a pixel, the lowest row first; Bitmap is its handle.
Public Function NewBits(ByVal Dc As LongLong, ByVal Wide As Long, ByVal High As Long, ByRef Bitmap As LongLong) As LongLong
    Dim h(0 To 9) As Long                         ' BITMAPINFOHEADER
    h(0) = 40: h(1) = Wide: h(2) = High: h(3) = &H200001
    Bitmap = Win32.CreateDIBSection(Dc, VarPtr(h(0)), 0, VarPtr(NewBits), 0, 0)
    If Bitmap = 0 Then FormError 480
End Function

' A texture of Rows (the highest row first, colors times alpha), which it frees.
Private Function TextureOfRows(ByVal Rows As LongLong, ByVal Wide As Long, ByVal High As Long) As LongLong
    Dim b As LongLong
    b = g_bytes_new_take(Rows, Wide * 4^ * High)
    TextureOfRows = gdk_memory_texture_new(Wide, High, 0, b, Wide * 4^)               ' GDK_MEMORY_B8G8R8A8_PREMULTIPLIED
    g_bytes_unref b
End Function

' A texture of a bitmap's bits (GDI leaves the alpha at 0). Clear: what has this color is clear in it, -1: nothing; the bits have red at the top.
Public Function SolidTexture(ByVal Bits As LongLong, ByVal Wide As Long, ByVal High As Long, Optional ByVal Clear As Long = -1) As LongLong
    Dim p As LongLong, a As LongLong, b As LongLong, y As Long, x As Long, c As Long
    p = g_malloc(Wide * 4^ * High)
    Win32.GdiFlush
    For y = 0 To High - 1
        a = Bits + (High - 1 - y) * 4^ * Wide: b = p + y * 4^ * Wide
        If Clear < 0 Then
            For x = 0 To Wide - 1
                MemLong(b + x * 4^) = MemLong(a + x * 4^) Or &HFF000000
            Next
        Else
            For x = 0 To Wide - 1
                c = MemLong(a + x * 4^) And &HFFFFFF
                If c = Clear Then MemLong(b + x * 4^) = 0 Else MemLong(b + x * 4^) = c Or &HFF000000
            Next
        End If
    Next
    SolidTexture = TextureOfRows(p, Wide, High)
End Function

' A color as a bitmap's bits have it: red at the top.
Public Function BitsColor(ByVal Color As Long) As Long
    Dim c As Long
    c = RealColor(Color)
    BitsColor = (c And 255) * 65536 Or (c And 65280) Or ((c \ 65536) And 255)
End Function

' What a GtkShape or GtkLine draws in the pixels from X, Y of its container.
Public Function TextureOfDrawn(ByVal Drawn As GtkDrawn, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long) As LongLong
    TextureOfDrawn = TextureOf(Nothing, Drawn, 0, X, Y, Wide, High)
End Function

' The picture for a row: 1 a folder, 2 an open one; 3 to 7 a drive that is removable, fixed, in the network, a CD, of memory. It stays with the program.
Public Function ListIcon(ByVal Kind As Long) As LongLong
    Dim t As LongLong
    If Kind < 1 Or Kind > 7 Then Exit Function
    If mIcons(Kind) = 0 Then
        t = TextureOf(Nothing, Nothing, Kind, 0, 0, 16, 13)
        If AtomicCompareExchange(mIcons(Kind), t, 0) <> 0 Then g_object_unref t                ' (another thread was quicker)
    End If
    ListIcon = mIcons(Kind)
End Function

' Mask: the color of a bitmap that is clear, -1 for none; then the size is the picture's own.
Public Function TextureOfPicture(ByVal Pic As StdPicture, ByVal Wide As Long, ByVal High As Long, Optional ByVal Mask As Long = -1) As LongLong
    If Pic Is Nothing Then Exit Function
    If Not Pic.IsEmpty Then TextureOfPicture = TextureOf(Pic, Nothing, 0, 0, 0, Wide, High, Mask)
End Function

' Pic as Wide x High pixels; 0 for an empty one. What is clear in it stays clear: it is drawn on black and on white, and the difference says how solid each
' pixel is, whatever kind of picture it is.
Private Function TextureOf(ByVal Pic As StdPicture, ByVal Drawn As GtkDrawn, ByVal Icon As Long, ByVal Left As Long, ByVal Top As Long, ByVal Wide As Long, ByVal High As Long, Optional ByVal Mask As Long = -1) As LongLong
    Dim dc As LongLong, m As LongLong, bmp(0 To 1) As LongLong, bits(0 To 1) As LongLong, old As LongLong, i As Long, r(0 To 3) As Long, last As Long
    Dim p As LongLong, a As LongLong, b As LongLong, c As LongLong, x As Long, y As Long, k As Long
    If Wide < 1 Or High < 1 Then Exit Function
    dc = Win32.GetDC(0)
    m = Win32.CreateCompatibleDC(dc)
    Win32.ReleaseDC 0, dc
    last = 1
    If Not Pic Is Nothing Then If Pic.FillsAll And Mask < 0 Then last = 0
    r(2) = Wide: r(3) = High
    For i = 0 To last
        bits(i) = NewBits(m, Wide, High, bmp(i))
        If i = 0 Then old = Win32.SelectObject(m, bmp(0)) Else Win32.SelectObject m, bmp(1)
        Win32.FillRect m, VarPtr(r(0)), Win32.GetStockObject(IIf(i = 0, 4, 0))        ' BLACK_BRUSH, WHITE_BRUSH
        If Not Pic Is Nothing Then
            If Mask >= 0 Then Pic.DrawOn m, 0, 0, Mask, False Else Pic.Draw m, 0, 0, Wide, High, 0, 0, Pic.PixW, Pic.PixH, vbSrcCopy
        ElseIf Not Drawn Is Nothing Then
            Drawn.DrawOn m, Left, Top
        ElseIf Icon < 3 Then
            FolderIcon m, 0, 0, Icon = 2
        Else
            DriveIcon m, 0, 0, Icon - 1
        End If
    Next
    Win32.GdiFlush
    If last = 0 Then
        TextureOf = SolidTexture(bits(0), Wide, High)
    Else
        p = g_malloc(Wide * 4^ * High)
        For y = 0 To High - 1
            a = bits(0) + (High - 1 - y) * 4^ * Wide: b = bits(1) + (High - 1 - y) * 4^ * Wide: c = p + y * 4^ * Wide
            For x = 0 To Wide - 1
                k = 255 - (((MemLong(b + x * 4^) \ 256) And 255) - ((MemLong(a + x * 4^) \ 256) And 255))
                If k > 255 Then k = 255
                If k < 0 Then k = 0
                MemLong(c + x * 4^) = (MemLong(a + x * 4^) And &HFFFFFF) Or (IIf(k > 127, k - 256, k) * &H1000000)
            Next
        Next
        TextureOf = TextureOfRows(p, Wide, High)
    End If
    Win32.SelectObject m, old
    Win32.DeleteDC m
    For i = 0 To last: Win32.DeleteObject bmp(i): Next
End Function

' A pointer that shows Pic; 0 for an empty one. The caller frees it.
Public Function PointerOf(ByVal Pic As StdPicture) As LongLong
    Dim t As LongLong, x As Long, y As Long
    If Pic Is Nothing Then Exit Function
    t = TextureOfPicture(Pic, Pic.PixW, Pic.PixH)
    If t = 0 Then Exit Function
    Pic.HotSpot x, y
    PointerOf = gdk_cursor_new_from_texture(t, x, y, 0)
    g_object_unref t
End Function

' The icon of a window, in the sizes that systems show.
Public Sub PutIcon(ByVal Window As LongLong, ByVal Icon As StdPicture)
    Dim list As LongLong, t(0 To 3) As LongLong, i As Long, n As Long, p As StdPicture, h As LongLong, s As LongLong
    s = gtk_native_get_surface(Window)
    If s = 0 Then Exit Sub
    For i = 0 To 3
        n = Choose(i + 1, 16, 24, 32, 48)
        Set p = Icon
        h = Icon.IconOf(n)
        If h <> 0 Then Set p = New StdPicture: p.TakeIcon h, n
        t(i) = TextureOfPicture(p, n, n)
        If h <> 0 Then Win32.DestroyIcon h
        If t(i) <> 0 Then list = g_list_append(list, t(i))
    Next
    gdk_toplevel_set_icon_list s, list
    g_list_free list
    For i = 0 To 3
        If t(i) <> 0 Then g_object_unref t(i)
    Next
End Sub

' A color that the theme names, for what is drawn beside GTK's own: Otherwise when it has none of that name.
Public Function ThemeColor(ByVal Widget As LongLong, ByRef Name As String, ByVal Otherwise As Long) As Long
    Dim c(0 To 3) As Single                       ' GdkRGBA
    ThemeColor = Otherwise
    If Widget = 0 Then Exit Function
    If gtk_style_context_lookup_color(gtk_widget_get_style_context(Widget), U(Name), VarPtr(c(0))) = 0 Then Exit Function
    ThemeColor = RGB(c(0) * 255, c(1) * 255, c(2) * 255)
End Function
