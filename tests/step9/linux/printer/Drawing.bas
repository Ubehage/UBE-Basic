Attribute VB_Name = "Drawing"
Option Console
Dim mLast As String

Sub Choose1(ByVal Name As String)
    Dim p As Printer
    For Each p In Printers
        If p.DeviceName = Name Then Set Printer = p
    Next
End Sub

Sub Note(ByVal S As String)
    Console.WriteLine S & IIf(Err.Number, "  ERR " & Err.Number & " " & Err.Description, "")
    Err.Clear
End Sub

Sub Main()
    Dim i As Long, t As Double
    Console.Show
    Choose1 IIf(Command$ = "", "ube_raw", Command$)
    t = Timer
    On Error Resume Next
    Printer.FontName = "Arial": Printer.FontSize = 12
    Printer.Print "First line"; Tab(20); "tab 20"; Spc(3); 1.5; -2, "zone"
    Printer.Print
    Printer.FontBold = True: Printer.Print "Bold ";: Printer.FontBold = False: Printer.FontItalic = True: Printer.Print "italic ";: Printer.FontItalic = False
    Printer.FontUnderline = True: Printer.Print "under ";: Printer.FontUnderline = False: Printer.FontStrikethru = True: Printer.Print "strike": Printer.FontStrikethru = False
    Printer.ForeColor = vbRed: Printer.Print "red ";: Printer.ForeColor = RGB(0, 128, 0): Printer.Print "green": Printer.ForeColor = 0
    For i = 6 To 36 Step 6: Printer.FontSize = i: Printer.Print i;: Next
    Printer.Print
    Printer.FontSize = 10
    Note "after texts: " & Printer.CurrentX & "," & Printer.CurrentY
    For i = 0 To 6
        Printer.DrawStyle = i: Printer.Line (500, 4000 + i * 150)-(4500, 4000 + i * 150)
    Next
    Printer.DrawStyle = 0
    For i = 1 To 5
        Printer.DrawWidth = i * 4: Printer.Line (5000, 4000 + i * 200)-(8000, 4000 + i * 200), QBColor(i)
    Next
    Printer.DrawWidth = 1
    For i = 0 To 7
        Printer.FillStyle = i: Printer.FillColor = QBColor(i + 1): Printer.Line (500 + i * 1100, 5500)-Step(900, 700), vbBlue, B
    Next
    Printer.Line (500, 6400)-Step(900, 700), vbGreen, BF
    Printer.FillStyle = 0: Printer.FillColor = vbYellow
    Printer.Circle (2500, 6750), 350, vbRed
    Printer.Circle (3500, 6750), 350, vbRed, , , 0.5
    Printer.Circle (4500, 6750), 350, vbRed, -0.5, -2
    Printer.FillStyle = 1
    Printer.Circle (5500, 6750), 350, vbBlue, 0.5, 4
    Printer.DrawWidth = 20: Printer.PSet (6500, 6750), vbMagenta: Printer.DrawWidth = 1: Printer.PSet (7000, 6750)
    Note "after shapes: " & Printer.CurrentX & "," & Printer.CurrentY
    Printer.PaintPicture LoadPicture("rgb24.bmp"), 500, 7500
    Printer.PaintPicture LoadPicture("rgb24.bmp"), 2000, 7500, 2000, 1000
    Printer.PaintPicture LoadPicture("shape.wmf"), 4500, 7500, 1500, 1500
    Printer.PaintPicture LoadPicture("shape.emf"), 6500, 7500
    Printer.PaintPicture LoadPicture("icons.ico"), 8500, 7500
    Printer.PaintPicture LoadPicture("clear.gif"), 9200, 7500, 1000, 1000
    Printer.PaintPicture LoadPicture("rgb24.bmp"), 500, 9300, 1000, 1000, 100, 100, 300, 300
    Note "pictures"
    ' drawing modes: over stripes
    Printer.FillStyle = 0
    For i = 1 To 16
        Printer.DrawMode = 13: Printer.FillColor = QBColor(i - 1): Printer.Line (2000 + i * 400, 9300)-Step(400, 300), QBColor(i - 1), B
        Printer.DrawMode = i: Printer.FillColor = vbYellow: Printer.Line (2050 + i * 400, 9400)-Step(300, 600), vbRed, B
    Next
    Printer.DrawMode = 13
    Printer.FillStyle = 1
    Note "modes"
    Printer.CurrentX = 0: Printer.CurrentY = 10500
    Printer.FontName = "Times New Roman": Printer.FontSize = 14
    Printer.Print "Times: Gr" & ChrW$(252) & ChrW$(223) & "e, " & ChrW$(937) & ChrW$(956) & ChrW$(8364) & " fi AV To. " & ChrW$(26085) & ChrW$(26412) & " " & ChrW$(1513) & ChrW$(1500) & ChrW$(1493) & ChrW$(1501)
    Printer.FontName = "Courier New": Printer.FontBold = True: Printer.FontItalic = True
    Printer.Print "Courier bold italic 0123456789"
    Printer.FontBold = False: Printer.FontItalic = False
    Printer.FontName = "Wingdings": Printer.Print "abcJKL"
    Printer.FontName = "Comic Sans MS": Printer.FontBold = True: Printer.Print "Comic bold (" & Printer.FontName & ")"
    Printer.FontName = "Arial": Printer.FontBold = False
    Note "fonts"
    Printer.NewPage
    Printer.Print "Second page"
    Printer.EndDoc
    Note "end " & Format$(Timer - t, "0.00") & " s"
End Sub
