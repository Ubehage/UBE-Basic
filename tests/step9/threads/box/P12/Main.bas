Attribute VB_Name = "Main"
Option Explicit
Private mPen As New Mutex
Sub Main()
    TkStart "P12", 90
    FMain.Show
    CallNew Boss()
End Sub
Function Colour(ByVal No As Long) As Long
    Colour = Choose(No + 1, vbRed, vbGreen, vbBlue, vbMagenta)
End Function
Sub Work(ByVal No As Long)
    Dim i As Long, X As Long, Y As Long, C As Long, P As StdPicture
    C = Colour(No)
    For i = 0 To 1500
        X = i Mod 90: Y = (i \ 90) * 4
        FMain.picA(No).PSet (X, Y), C
        If i Mod 50 = 0 Then
            If FMain.picA(No).Point(X, Y) <> C Then Check False, "Point " & No & ": " & Hex$(FMain.picA(No).Point(X, Y))
            FMain.picA(No).Line (0, 80)-(90, 95), C, BF
            FMain.picA(No).Circle (45, 70), 10, C
        End If
    Next i
    For i = 1 To 60
        SyncLock mPen
            FMain.CurrentX = 120 + (i Mod 20) * 240: FMain.CurrentY = 1800 + No * 700 + (i \ 20) * 220
            FMain.ForeColor = C
            FMain.Print "#";
            If FMain.ForeColor <> C Then Check False, "ForeColor changed inside the lock"
        End SyncLock
    Next i
    For i = 1 To 20
        SyncLock mPen
            Set P = FMain.picA(No).Image
            FMain.picCopy.PaintPicture P, 0, 0
            If FMain.picCopy.Point(45, 88) <> C Then Check False, "copy of " & No & " has " & Hex$(FMain.picCopy.Point(45, 88))
        End SyncLock
    Next i
    SavePicture FMain.picA(No).Image, App.Path & "\p12-" & No & ".bmp"
    SyncLock mPen
        Set FMain.picCopy.Picture = LoadPicture(App.Path & "\p12-" & No & ".bmp")
        CheckIs FMain.picCopy.Point(45, 88), C, "loaded picture"
    End SyncLock
    Kill App.Path & "\p12-" & No & ".bmp"
End Sub
Sub Boss()
    Dim J(0 To 3) As Thread, i As Long
    WaitForm "P12 drawing"
    For i = 0 To 3: Set J(i) = CallNew Work(i): Next i
    For i = 0 To 3: J(i).Wait: Next i
    For i = 0 To 3
        CheckIs FMain.picA(i).Point(0, 0), Colour(i), "first dot": CheckIs FMain.picA(i).Point(45, 88), Colour(i), "bar"
    Next i
    Pause 700
    Unload FMain
    TkDone
End Sub
