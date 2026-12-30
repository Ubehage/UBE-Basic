Attribute VB_Name = "Draws"
' Drawing on GTK's forms and picture boxes, and pictures. Draws.exe writes draws.txt (expected-draws.txt); "show" stays open. picture.ico has to be beside the program.
Option Explicit

Private mFile As Integer

Public Sub Tell(ByVal Text As String)
    If mFile <> 0 Then Print #mFile, Text
End Sub

Private Sub Pause(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
    Loop
End Sub

Private Sub Try(ByVal What As String)
    Tell What & ": " & Err.Number & " " & Err.Description
    Err.Clear
End Sub

Private Sub Fill()
    Dim i As Long
    With GDraws.Picture1
        For i = 0 To .ScaleWidth - 1
            .PSet (i, 80 - i \ 3), RGB(i, 0, 255 - i)
        Next
        .FillStyle = 0
        .FillColor = vbYellow
        .Circle (120, 30), 20, vbBlack
        .Line (5, 5)-Step(30, 20), vbBlue, B
        .CurrentX = 5: .CurrentY = 60
        .FontBold = True
        GDraws.Picture1.Print "Bold"; Tab(10); "Tab"
    End With
    Set GDraws.Image1.Picture = LoadPicture(App.Path & "/picture.ico")
    Set GDraws.Image2.Picture = LoadPicture(App.Path & "/picture.ico", vbLPLarge)
    Set GDraws.Picture3.Picture = LoadPicture(App.Path & "/picture.ico")
End Sub

Sub Main()
    Dim i As Long, p As StdPicture, x As Long
    If Command$ = "show" Then
        GDraws.Show
        Fill
        Set GDraws.Image3.Picture = GDraws.Picture1.Image
        GDraws.Width = GDraws.Width + 600
        Exit Sub
    End If
    mFile = FreeFile
    Open "draws.txt" For Output As #mFile
    GDraws.Show
    Pause 0.6
    Fill
    Pause 0.3
    With GDraws
    Tell "-- places"
    Tell .Bar1.Top & " " & .Bar1.Width & " " & .Bar1.ScaleWidth & " " & .Command1.Container.Name
    Tell .Picture1.ScaleWidth & " " & .Picture1.ScaleHeight & " " & .Picture1.ScaleMode & " " & .Picture2.ScaleWidth
    Tell .Image1.Width & " " & .Image1.Height & " " & .Image2.Width & " " & .Image1.Picture.Type
    Tell "-- drawn"
    Tell Hex$(.Picture1.Point(120, 30)) & " " & Hex$(.Picture1.Point(5, 5)) & " " & Hex$(.Picture1.Point(50, 64)) & " " & .Picture1.Point(1000, 5)
    Tell .Picture1.CurrentX & " " & (.Picture1.CurrentY > 65) & " " & (.Picture1.TextWidth("ab") > .Picture1.TextWidth("a")) & " " & (.Picture1.TextHeight("a") > 8)
    Tell Hex$(.Picture2.Point(300, 200)) & " " & Hex$(.Picture2.Point(2000, 100))
    Tell .Paints & " " & .BoxPaints
    .Refresh
    .Picture2.Refresh
    Tell .Paints & " " & .BoxPaints
    .Picture2.Cls
    Tell Hex$(.Picture2.Point(300, 200)) & " " & .Picture2.CurrentX
    .Picture2.BackColor = vbWhite
    Pause 0.2
    Tell .BoxPaints & " " & Hex$(.Picture2.Point(2000, 100)) & " " & Hex$(.Picture2.Point(300, 200))
    .Picture2.AutoRedraw = True
    .Picture2.Cls
    .Picture2.PSet (150, 150), vbMagenta
    .Picture2.AutoRedraw = False
    .Picture2.PSet (600, 150), vbCyan
    Tell Hex$(.Picture2.Point(150, 150)) & " " & Hex$(.Picture2.Point(600, 150))
    .Picture2.Cls
    Tell Hex$(.Picture2.Point(150, 150)) & " " & Hex$(.Picture2.Point(600, 150))
    Tell "-- sizes"
    .Picture2.Width = 1500
    x = .Paints
    .Width = .Width + 600
    Pause 0.4
    Tell .Paints - x & " " & .Bar1.Width
    .Picture2.Scale (0, 0)-(10, 100)
    Tell .Picture2.ScaleWidth & " " & .Picture2.ScaleHeight & " " & .Picture2.ScaleMode & " " & .Picture2.ScaleX(1, 1, 3)
    .Picture2.BorderStyle = 0
    Tell .Picture2.ScaleX(10, 0, 1)
    Tell "-- pictures"
    Set p = .Picture1.Image
    Tell p.Type & " " & Round(.ScaleX(p.Width, vbHimetric, vbPixels)) & " " & Round(.ScaleY(p.Height, vbHimetric, vbPixels))
    SavePicture .Picture1.Image, "drawn.bmp"
    Set .Picture3.Picture = LoadPicture("drawn.bmp")
    .Picture3.PaintPicture p, 0, 0, 600, 450
    Set .Image3.Picture = p
    Tell .Image3.Width & " " & .Image3.Height
    Set .Image3.Picture = Nothing
    Tell .Image3.Picture.Type & " " & .Image3.Width
    On Error Resume Next
    .Picture1.DrawWidth = 0
    Try "DrawWidth"
    .Picture1.ScaleMode = 9
    Try "ScaleMode"
    .Picture1.PaintPicture .Image3.Picture, 0, 0
    Try "PaintPicture"
    Set .Icon = .Picture1.Image
    Try "Icon"
    On Error GoTo 0
    Tell "-- speed"
    Dim t As Double
    t = Timer
    For i = 1 To 20000
        .Picture1.Line (i Mod 150, 0)-(150 - i Mod 150, 90), i * 100
    Next
    Tell Timer - t < 3
    Open "drawstime.txt" For Output As #9
    Print #9, "20000 items: " & Format$(Timer - t, "0.000") & " s, lines"
    t = Timer
    For i = 1 To 100
        .Picture1.Cls
        .Picture1.Line (i, 0)-(i, 90)
        DoEvents
    Next
    Print #9, "20000 items: " & Format$(Timer - t, "0.000") & " s, 100 pictures shown"
    Close #9
    End With
    Unload GDraws
    Tell "Forms " & Forms.Count
    Close #mFile
End Sub
