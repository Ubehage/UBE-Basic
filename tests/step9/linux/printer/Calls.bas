Attribute VB_Name = "Calls"
Option Console
' Drawing on the printer's hDC with the library's calls: pens, brushes, regions, copying from the page and to it.

Sub Main()
    Dim h As LongPtr, i As Long, o As LongPtr, b As LongPtr, bits(0 To 7) As Integer, r As LongPtr, m As LongPtr, x As Long, p As Printer
    Console.Show
    For Each p In Printers
        If p.DeviceName = "ube_raw" Then Set Printer = p
    Next
    Printer.PrintQuality = 300
    Printer.Print "1 pens  2 brushes  3 regions  4 copies": h = Printer.hDC
    ' 1: styles, widths, inside the frame
    For i = 0 To 6
        o = Gdi.SelectObject(h, Gdi.CreatePen(i, 0, vbBlue)): Gdi.Rectangle h, 100 + i * 220, 150, 280 + i * 220, 300: Gdi.SelectObject h, o
        o = Gdi.SelectObject(h, Gdi.CreatePen(i, 1 + i * 5, vbRed)): Gdi.RoundRect h, 100 + i * 220, 350, 280 + i * 220, 500, 60, 60
        Gdi.Ellipse h, 100 + i * 220, 550, 280 + i * 220, 700: Gdi.SelectObject h, o
    Next
    ' 2: solid, hatched, patterns
    For i = 0 To 7: bits(i) = IIf(i < 4, &HF0, &HF): Next
    Gdi.SetBkColor h, vbYellow
    For i = 0 To 6
        If i = 6 Then b = Gdi.CreatePatternBrush(Gdi.CreateBitmap(8, 8, 1, 1, VarPtr(bits(0)))) Else b = Gdi.CreateHatchBrush(i, vbBlack)
        o = Gdi.SelectObject(h, b): Gdi.Rectangle h, 100 + i * 220, 750, 280 + i * 220, 900: Gdi.SelectObject h, o
    Next
    ' 3: a ring as clipping, inside it a hatch and text
    i = Gdi.SaveDC(h)
    r = Gdi.CreateRectRgn(100, 1000, 700, 1400): m = Gdi.CreateRectRgn(250, 1100, 550, 1300)
    Gdi.CombineRgn r, r, m, 4: Gdi.SelectClipRgn h, r
    b = Gdi.CreateSolidBrush(RGB(128, 200, 255)): o = Gdi.SelectObject(h, b): Gdi.Rectangle h, 0, 900, 900, 1500: Gdi.SelectObject h, o
    Printer.CurrentX = 480: Printer.CurrentY = 1040 * 4.8: Printer.FontSize = 14: Printer.Print "Clipped by a ring, clipped by a ring, clipped"
    Gdi.RestoreDC h, i
    ' 4: a part of the page, copied beside it; turned round; pixels
    Console.WriteLine "blt " & Gdi.BitBlt(h, 900, 1000, 600, 400, h, 100, 1000, &HCC0020)
    Console.WriteLine "not " & Gdi.BitBlt(h, 1550, 1000, 600, 400, h, 100, 1000, &H330008)
    Gdi.BitBlt h, 1700, 1100, 200, 100, 0, 0, 0, &H550009
    Console.WriteLine "pixel in the ring " & Hex$(Gdi.GetPixel(h, 400, 1020)) & ", in the hole " & Hex$(Gdi.GetPixel(h, 400, 1210)) & ", in the copy " & Hex$(Gdi.GetPixel(h, 1200, 1020)) & ", outside " & Hex$(Gdi.GetPixel(h, -5, 1))
    For x = 0 To 99: Gdi.SetPixel h, 100 + x * 2, 1500 + x, RGB(x * 2, 0, 255 - x * 2): Next
    Console.WriteLine "clip left: " & Gdi.GetPixel(h, 10, 10)
    Printer.CurrentX = 480: Printer.CurrentY = 1650 * 4.8: Printer.FontSize = 24
    Printer.FontName = "Noto Sans Hebrew": Printer.FontBold = True: Printer.Print "Bold"; : Printer.FontItalic = True: Printer.Print " bold italic ";: Printer.FontBold = False: Printer.Print "italic"
    Printer.FontName = "Noto Sans Mono CJK JP": Printer.FontItalic = True: Printer.Print "Leaning " & ChrW$(&H65E5) & ChrW$(&H672C): Printer.FontItalic = False: Printer.Print "Upright " & ChrW$(&H65E5) & ChrW$(&H672C)
    Printer.EndDoc
    Console.WriteLine "end " & Err.Description
End Sub
