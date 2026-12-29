Attribute VB_Name = "Settings"
Option Console
Sub Take(ByVal Name As String)
    Dim p As Printer
    For Each p In Printers
        If p.DeviceName = Name Then Set Printer = p
    Next
End Sub
Sub Show(ByVal S As String)
    Console.WriteLine S & ": side " & Printer.Orientation & " paper " & Printer.PaperSize & " bin " & Printer.PaperBin & " q " & Printer.PrintQuality & " color " & Printer.ColorMode & " dup " & Printer.Duplex & " cop " & Printer.Copies & " zoom " & Printer.Zoom & " | " & Printer.Width & "x" & Printer.Height & " scale " & Printer.ScaleWidth & "x" & Printer.ScaleHeight & " tpp " & Printer.TwipsPerPixelX
    If Err Then Console.WriteLine "   ERR " & Err.Number & " " & Err.Description: Err.Clear
End Sub
Sub Page(ByVal S As String)
    Printer.FontSize = 20
    Printer.Print S
    Printer.Print "upper left corner"
    Printer.Line (0, 0)-(Printer.ScaleWidth - 30, Printer.ScaleHeight - 30), vbRed, B
    Printer.Line (0, 0)-(Printer.ScaleWidth, Printer.ScaleHeight), vbBlue
    Printer.CurrentX = Printer.ScaleWidth - 4000: Printer.CurrentY = Printer.ScaleHeight - 600
    Printer.Print "lower right corner"
End Sub
Sub Main()
    Dim a() As String, i As Long, k As Long
    Console.Show
    a = Split(Command$, " ")
    Take a(0)
    On Error Resume Next
    Show "begin"
    For i = 1 To UBound(a)
        k = Val(Mid$(a(i), 2))
        Select Case Left$(a(i), 1)
        Case "o": Printer.Orientation = k
        Case "p": Printer.PaperSize = k
        Case "b": Printer.PaperBin = k
        Case "q": Printer.PrintQuality = k
        Case "c": Printer.ColorMode = k
        Case "d": Printer.Duplex = k
        Case "n": Printer.Copies = k
        Case "z": Printer.Zoom = k
        Case "w": Printer.Width = k
        Case "h": Printer.Height = k
        Case "P": Page a(i): Printer.NewPage
        End Select
        Show a(i)
    Next
    Page "last"
    Show "drawn"
    Printer.EndDoc
    Show "end"
End Sub
