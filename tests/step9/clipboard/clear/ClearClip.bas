Attribute VB_Name = "ClearClip"
' Pictures that something shows through, on the clipboard. What it is told on the command line:
'   own FILES        puts each there and takes it back; also what replaces what; results.txt
'   put FILE SECONDS puts one there and stays so long
'   take FILE        takes what another program put there, and compares it with the file; taken.bmp or taken.gif, taken.txt
'   show SECONDS FILES   draws, on stripes of colors, each file and beside it what comes back from the clipboard
Option Explicit

#If Win32 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByVal cx As Long, ByVal cy As Long, ByVal Flags As Long) As Long
#End If

Private Sub Rest(ByVal Seconds As Double)
    Dim t As Double
    t = Timer + Seconds
    Do While Timer < t: DoEvents: Loop
End Sub

Private Function Far(ByVal A As Long, ByVal B As Long) As Long
    Dim k As Long
    For k = 0 To 2
        If Abs((A And 255) - (B And 255)) > Far Then Far = Abs((A And 255) - (B And 255))
        A = A \ 256: B = B \ 256
    Next
End Function

' How many dots two pictures give differently on a ground of a color, and by how much at most (of 255).
Private Function Differ(ByVal A As StdPicture, ByVal B As StdPicture, ByVal Ground0 As Long, ByRef Shown As Long) As String
    Dim x As Long, y As Long, w As Long, h As Long, i As Long, n As Long, most As Long
    w = Ground.ScaleX(A.Width, vbHimetric, vbPixels): h = Ground.ScaleY(A.Height, vbHimetric, vbPixels)
    For i = 0 To 1
        If Ground.Box.UBound < i Then Load Ground.Box(i)
        Ground.Box(i).Width = w: Ground.Box(i).Height = h
        Ground.Box(i).BackColor = Ground0
        Ground.Box(i).Cls
    Next
    Ground.Box(0).PaintPicture A, 0, 0
    Ground.Box(1).PaintPicture B, 0, 0
    Shown = 0
    For y = 0 To h - 1
        For x = 0 To w - 1
            i = Ground.Box(0).Point(x, y)
            If i <> Ground.Box(1).Point(x, y) Then n = n + 1: If Far(i, Ground.Box(1).Point(x, y)) > most Then most = Far(i, Ground.Box(1).Point(x, y))
            If i = Ground0 Then Shown = Shown + 1
        Next
    Next
    Differ = n
    If n > 0 Then Differ = n & " (by " & most & ")"
End Function

Private Function Compared(ByVal Name As String, ByVal B As StdPicture) As String
    Dim a As StdPicture, red As String, blue As String, n As Long, k As Long
    Set a = LoadPicture(Name)
    red = Differ(a, B, vbRed, n)
    blue = Differ(a, B, vbBlue, k)
    Compared = Name & ": type " & B.Type & ", " & IIf(a.Width = B.Width And a.Height = B.Height, "the same size", "ANOTHER SIZE") & _
        ", other dots on red " & red & ", on blue " & blue & ", ground seen " & n & " " & k
End Function

Private Function Bytes(ByVal Picture As StdPicture, ByVal Original As Boolean) As String
    Dim b() As Byte, i As LongLong, s As LongLong
    Picture.KeepOriginalFormat = Original
    SavePicture Picture, "saved.tmp"
    Picture.KeepOriginalFormat = False
    Open "saved.tmp" For Binary As #2
    ReDim b(0 To LOF(2) - 1)
    Get #2, , b
    Close #2
    Kill "saved.tmp"
    For i = 0 To UBound(b): s = (s * 31 + b(i)) Mod 1000000007: Next
    Bytes = UBound(b) + 1 & "/" & s
End Function

Private Sub Own(Files() As String)
    Dim i As Long, p As StdPicture
    Open "results.txt" For Output As #1
    For i = 1 To UBound(Files)
        Clipboard.Clear
        Clipboard.SetData LoadPicture(Files(i))
        Print #1, Compared(Files(i), Clipboard.GetData)
        Print #1, "  as 2 and 8 the same: " & (Bytes(Clipboard.GetData(2), True) = Bytes(Clipboard.GetData(8), True)) & ", formats " & _
            Clipboard.GetFormat(2) & " " & Clipboard.GetFormat(8) & " " & Clipboard.GetFormat(1)
        If Files(i) Like "*.png" Then
            Print #1, "  its file again: " & (Bytes(Clipboard.GetData, True) = Bytes(LoadPicture(Files(i)), True)) & ", as a bitmap file: " & _
                (Bytes(Clipboard.GetData, False) = Bytes(LoadPicture(Files(i)), False))
        End If
        Clipboard.SetData Clipboard.GetData
        Print #1, "  once more: " & Compared(Files(i), Clipboard.GetData)
    Next
    Clipboard.Clear
    Clipboard.SetText "a"
    Clipboard.SetData LoadPicture("soft.png")
    Clipboard.SetText "b"
    Print #1, "beside a text " & Clipboard.GetText & ": " & Compared("soft.png", Clipboard.GetData)
    Clipboard.SetData LoadPicture("rgb24.bmp")
    Print #1, "then a solid one, " & Clipboard.GetText & ": " & Compared("rgb24.bmp", Clipboard.GetData)
    Close #1
End Sub

Private Sub Show(ByVal Seconds As Double, Files() As String)
    Dim i As Long, x As Long, a As StdPicture, colors As Variant
    colors = Array(&H4080FF, &H60C040, &HFF8040, &HFF60FF, &H40FFFF, &HFFFFFF, &H404040)
    Ground.Width = 60 * Screen.TwipsPerPixelX * 14: Ground.Height = Screen.TwipsPerPixelY * 420
    For i = 0 To 419 Step 12: Ground.Line (0, i)-Step(900, 11), colors((i \ 12) Mod 7), BF: Next
    For i = 2 To UBound(Files)
        Set a = LoadPicture(Files(i))
        Clipboard.Clear
        Clipboard.SetData a
        x = 10 + ((i - 2) Mod 3) * 270
        Ground.PaintPicture a, x, 10 + ((i - 2) \ 3) * 130
        Ground.PaintPicture Clipboard.GetData, x + 130, 10 + ((i - 2) \ 3) * 130
    Next
    Ground.Left = 0: Ground.Top = 0
    Ground.Show
#If Win32 Then
    SetWindowPos Ground.hWnd, -1, 0, 0, 0, 0, 3               ' over all others: the picture of the screen shows it whole
#End If
    Rest Seconds
End Sub

Sub Main()
    Dim a() As String, p As StdPicture
    ChDrive App.Path: ChDir App.Path
    a = Split(Trim$(Command$), " ")
    Select Case a(0)
    Case "own": Own a
    Case "put"
        Clipboard.Clear
        Clipboard.SetData LoadPicture(a(1))
        Rest CDbl(a(2))
    Case "take"
        Open "taken.txt" For Append As #1
        Set p = Clipboard.GetData
        If p.Type = 0 Then Print #1, a(1) & ": no picture" Else Print #1, Compared(a(1), p)
        Close #1
        If p.Type <> 0 Then SavePicture p, "taken.bmp"
    Case "show"
        Show CDbl(a(1)), a
    End Select
    End
End Sub
