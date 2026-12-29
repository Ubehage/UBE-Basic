Attribute VB_Name = "Names"
' The list of fonts, the stock fonts and the names GetTextFace gives (Linux).
Option Explicit
Option Console
Sub Main()
    Dim l() As String, n As Long, i As Long, dc As LongLong, v As Variant, s As String, t As String, k As Long, q(0 To 2) As Long, bad As Long
    Console.Show
    n = FontsOf(0, l)
    For i = 1 To n - 1
        If StrComp(l(i - 1), l(i), vbTextCompare) >= 0 Then bad = bad + 1
    Next
    Console.WriteLine n & " fonts, " & bad & " out of order: " & l(0) & ", " & l(1) & " ... " & l(n - 1)
    Console.WriteLine "stock: " & (StockFont(13) <> 0) & " " & (StockFont(17) = StockFont(17)) & " deleted: " & Win32.DeleteObject(StockFont(17))
    dc = Win32.CreateCompatibleDC(0)
    Win32.SelectObject dc, StockFont(17)
    GetCharWidthInfo dc, VarPtr(q(0))
    GetCharWidth32W dc, 65, 67, VarPtr(q(0))
    Console.WriteLine "A B C of the stock font: " & q(0) & " " & q(1) & " " & q(2)
    For Each v In Array("arial", "Liberation Sans", "DejaVu Sans", "Helv", "Wingdings", "Webdings", "No Such Font", "")
        s = v: t = Space$(64)
        Win32.SelectObject dc, GdiFonts.CreateFontW(-11, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr(s))
        k = Win32.GetTextFaceW(dc, 64, StrPtr(t))
        Console.WriteLine "[" & s & "] -> [" & Left$(t, k - 1) & "]"
    Next
End Sub
