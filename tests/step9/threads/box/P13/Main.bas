Attribute VB_Name = "Main"
Option Explicit
Private Ready As Long, mClip As New Mutex, mPrn As New Mutex
Sub Main()
    TkStart "P13", 90
    FMain.Show
    CallNew Boss()
End Sub
Sub Work(ByVal No As Long)
    Dim i As Long, S As String, W As Single, W0 As Single, N As Long
    On Error GoTo Bad
    #If Linux Then
    #Else
    W0 = Printer.TextWidth("Hello")
    #End If
    For i = 1 To 40
        S = "text " & No & "." & i
        SyncLock mClip
            Clipboard.Clear: Clipboard.SetText S
            If Clipboard.GetText <> S Then Check False, "clipboard has <" & Clipboard.GetText & "> not <" & S & ">"
        End SyncLock
        Check Screen.Width > 5000 And Screen.TwipsPerPixelX = 15, "Screen"
        Check Screen.FontCount > 5, "fonts"
        Check Len(Screen.Fonts(i Mod 5)) > 0, "font name"
        Check App.Path <> "" And App.EXEName = "P13", "App"
        W = Printer.TextWidth("Hello")
        Check W = W0, "TextWidth of Printer " & W & " " & W0
        FMain.lblA.Caption = S
    Next i
    AtomicAdd Ready, 1: Do While AtomicAdd(Ready, 0) < 4: Pause 5: Loop
    #If Linux Then
    #Else
    SyncLock mPrn
        Printer.ScaleMode = vbMillimeters: Printer.CurrentX = No: Printer.CurrentY = No * 2
        CheckIs CLng(Printer.CurrentX), No, "CurrentX of Printer": CheckIs CLng(Printer.CurrentY), No * 2, "CurrentY of Printer"
        Printer.ScaleMode = vbTwips
    End SyncLock
    #End If
    N = Printers.Count
    Exit Sub
Bad:
    If Err.Number = 482 And Printers.Count = 0 Then Resume Next      ' (this computer has no printer)
    Check False, "error " & Err.Number & " " & Err.Description & " at i=" & i
    Resume Next
End Sub
Sub Boss()
    Dim J(1 To 4) As Thread, i As Long
    WaitForm "P13 shared objects"
    Note ":: printers " & Printers.Count
    For i = 1 To 4: Set J(i) = CallNew Work(i): Next i
    For i = 1 To 4: J(i).Wait: Next i
    Unload FMain
    TkDone
End Sub
