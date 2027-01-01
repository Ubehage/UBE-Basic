Attribute VB_Name = "MShares"
' Eight threads, each with a form, use what the whole program has only once: pictures, fonts, the lists of Screen and Printers, the log of App. What each gets is the same as Main got before, alone.
Option Explicit
Private Const WORDS As String = "Hamburgefonstiv 0123"
Private mPen As New Mutex, mWrong As Long, mUses As Long, mLines As Long
Private mWide(1 To 6) As Single, mFonts As Long, mFontName(0 To 9) As String, mPrinters As Long, mPrinterName(0 To 9) As String
Private mPicture As StdPicture, mFont As StdFont, mSharedWide As Single, mPicWide As Single, mPicHigh As Single, mFolder As String

Sub Main()
    Dim t(1 To 8) As Thread, i As Long, s As String, n As Long
    Open "Shares.txt" For Output As #1
    mFolder = App.Path & "\"
    #If Linux Then
        mFolder = App.Path & "/"
    #End If
    Load FShare
    With FShare.picAll
        For i = 1 To 6: .Font.Size = 6 + 3 * i: mWide(i) = .TextWidth(WORDS): Next
        Set mFont = New StdFont
        mFont.Name = .Font.Name: mFont.Size = 17: mFont.Bold = True
        Set .Font = mFont
        mSharedWide = .TextWidth(WORDS)
        For i = 0 To 15: FShare.picAll.Line (i * 120, 0)-(i * 120 + 119, 1200), QBColor(i), BF: Next
        SavePicture .Image, mFolder & "share0.bmp"
    End With
    Set mPicture = LoadPicture(mFolder & "share0.bmp")
    mPicWide = mPicture.Width: mPicHigh = mPicture.Height
    Unload FShare
    mFonts = Screen.FontCount
    For i = 0 To 9: If i < mFonts Then mFontName(i) = Screen.Fonts(i)
    Next
    mPrinters = Printers.Count
    For i = 0 To 9: If i < mPrinters Then mPrinterName(i) = Printers(i).DeviceName
    Next
    If Dir$(mFolder & "Lines.log") <> "" Then Kill mFolder & "Lines.log"
    App.StartLogging mFolder & "Lines.log", vbLogToFile
    For i = 1 To 8: Set t(i) = CallNew Uses(i): Next
    For i = 1 To 8: t(i).Wait: Next
    Open mFolder & "Lines.log" For Input As #2
    Do Until EOF(2)
        Line Input #2, s
        If InStr(s, "line ") > 0 Then n = n + 1: Check InStr(s, "line ") = InStrRev(s, "line ") And Right$(s, 3) = "end", "a line of the log: " & s
    Loop
    Close #2
    Check n = mLines, "lines in the log: " & n & " of " & mLines
    Kill mFolder & "share*.bmp"
    Note "uses " & mUses
    Note "good " & mUses - mWrong & ", wrong " & mWrong
    Close #1
End Sub

Sub Uses(ByVal K As Long)
    Dim f As New FShare, i As Long, n As Long, c As Long, p As StdPicture, x As StdFont
    On Error GoTo Failed
    f.Caption = "Shares " & K
    f.Left = 300 + ((K - 1) Mod 4) * 2900: f.Top = 600 + ((K - 1) \ 4) * 2400
    f.Show
    For i = 1 To 120
        n = 1 + (i + K) Mod 6
        Select Case (i * 7 + K) Mod 8
        Case 0, 1
            Set x = New StdFont
            x.Name = mFont.Name: x.Size = 6 + 3 * n
            Set f.picAll.Font = x
            Check f.picAll.TextWidth(WORDS) = mWide(n), "the width of a text, " & f.picAll.TextWidth(WORDS) & " and not " & mWide(n)
            f.picAll.Print WORDS
        Case 2
            Set f.picAll.Font = mFont
            Check f.picAll.TextWidth(WORDS) = mSharedWide, "the width in the shared font"
        Case 3
            f.picAll.PaintPicture mPicture, 0, 0
            f.picAll.PaintPicture mPicture, 0, 600, 2000, 600
            c = f.picAll.Point(n * 120 + 60, 300)
            Check c = QBColor(n), "a dot of the shared picture: " & Hex$(c)
        Case 4
            Set p = LoadPicture(mFolder & "share0.bmp")
            Check p.Width = mPicWide And p.Height = mPicHigh, "the size of a picture"
            Set f.picAll.Picture = p
            SavePicture f.picAll.Image, mFolder & "share" & K & ".bmp"
            Set p = LoadPicture(mFolder & "share" & K & ".bmp")
            f.picAll.PaintPicture p, 0, 0
            Check f.picAll.Point(n * 120 + 60, 300) = QBColor(n), "a dot of a picture that was saved"
            Set f.picAll.Picture = Nothing
        Case 5
            Check Screen.FontCount = mFonts, "the number of fonts"
            If n < mFonts Then Check Screen.Fonts(n) = mFontName(n), "the name of a font"
        Case 6
            Check Printers.Count = mPrinters, "the number of printers"
            If n < mPrinters Then Check Printers(n).DeviceName = mPrinterName(n), "the name of a printer"
        Case 7
            App.LogEvent "line " & K & " " & i & " " & String$(50 + 10 * n, CStr(K)) & " end"
            AtomicAdd mLines, 1
        End Select
        AtomicAdd mUses, 1
    Next
    Unload f
    Exit Sub
Failed:
    Check False, "error " & Err.Number & ", " & Err.Description & ", use " & (i * 7 + K) Mod 8
    Resume Next
End Sub

Private Sub Check(ByVal Good As Boolean, ByVal What As String)
    If Good Then Exit Sub
    If AtomicAdd(mWrong, 1) < 20 Then Note "WRONG: " & What
End Sub

Private Sub Note(ByVal Text As String)
    SyncLock mPen
        Print #1, Text
        Flush #1
    End SyncLock
End Sub
