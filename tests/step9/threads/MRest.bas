Attribute VB_Name = "MRest"
' Main has used the windows, has none left and computes without DoEvents: a worker's form must not wait for it. Results in Rest.txt: "wrong 0".
Option Explicit
Public gFail As Boolean
Private mDone As Long, mWrong As Long, mGo As Long, mReady As Long, mBad As Long, mBoxes As Long

Sub Worker()
    FRest.Show
    Unload FRest
    AtomicExchange mDone, 1
End Sub

' Reads and computes on, as Main does in the other cases.
Sub Reader(ByVal Milliseconds As Long)
    Dim w As Single, n As Long, last As Double
    w = Screen.Width: n = Forms.Count
    AtomicExchange mReady, 1
    last = Timer
    Do Until Timer - last > Milliseconds / 1000: Loop
End Sub

' All at the same moment: reads, and forms of its own.
Sub Crowd(ByVal Times As Long)
    Dim i As Long, f As FRest, w As Single
    On Error GoTo bad
    AtomicAdd mReady, 1
    Do Until AtomicAdd(mGo, 0) = 1: Loop
    For i = 1 To Times
        w = Screen.Width
        If Forms.Count < 0 Or w <= 0 Then AtomicAdd mBad, 1
        If i Mod 10 = 0 Then
            Set f = New FRest
            f.Caption = "crowd " & i
            If f.Caption <> "crowd " & i Then AtomicAdd mBad, 1
            Unload f
            Set f = Nothing
        End If
    Next
    Exit Sub
bad:
    AtomicAdd mBad, 1
End Sub

' Closes Main's form while Main shows a box, then the box.
Sub Closer(ByVal ByThread As Boolean)
    If ByThread Then Pause 500: Unload FRest
    Pause 900
    If AtomicAdd(mBoxes, 0) = 1 Then SendKeys "{ESC}"
End Sub

Private Sub Pause(ByVal Milliseconds As Long)
    Dim t As Thread
    Set t = CallNew Nap(Milliseconds)
    t.Wait
End Sub

Sub Nap(ByVal Milliseconds As Long)
    Dim last As Double
    last = Timer
    Do Until Timer - last > Milliseconds / 1000: Loop
End Sub

Sub Main()
    Dim i As Long, w As Single, n As Long, last As Double, s As String, f As FRest, t(1 To 6) As Thread, c As Object, boxes As Object
    Open "Rest.txt" For Output As #1
    Try "nothing"
    w = Screen.Width: Try "Screen"
    n = Forms.Count: Try "Forms.Count"
    For i = 0 To Forms.Count - 1: s = s & Forms(i).Name: Next: Try "Forms in a loop"
    On Error Resume Next
    s = Forms(5).Name: n = Err.Number: Err.Clear
    On Error GoTo 0
    Try "an error in Forms, number " & n
    On Error Resume Next
    s = Printer.DeviceName                          ' (error 484 where there is no printer)
    On Error GoTo 0
    Try "Printer"
    Clipboard.Clear: Clipboard.SetText "rest": s = Clipboard.GetText: Try "Clipboard"
    s = App.Title & App.Path: Try "App"
    s = FontNow(): Try "a font of its own"
    Set f = New FRest: f.Note = "x": Try "a form that is made and not loaded"
    Set f = Nothing: Try "and gone"
    gFail = True
    On Error Resume Next
    Load FRest: n = Err.Number: Err.Clear
    On Error GoTo 0
    Try "Load that fails, error " & n
    gFail = True
    On Error Resume Next
    FRest.Caption = "x": n = Err.Number: Err.Clear
    On Error GoTo 0
    Try "a property whose Load fails, error " & n
    FRest.Show: Unload FRest: Try "Show and Unload"
    FRest.Show: FRest.Finish: Try "Show, and it unloads itself"
    FRest.Show: Unload FRest: w = Screen.Width: n = Forms.Count: Try "Show, Unload, Screen, Forms"
    Set c = FRest.Box(0): Set boxes = FRest.Box: Unload FRest
    On Error Resume Next
    s = c.Text: n = Err.Number: Err.Clear
    Unload FRest                                    ' (reading it loaded that again)
    Try "a control of a closed form, error " & n
    i = boxes.Count: n = Err.Number: Err.Clear
    On Error GoTo 0
    Unload FRest
    Try "a control array of a closed form, error " & n
    Set c = Nothing: Set boxes = Nothing
    FRest.Timer1.Enabled = True: FRest.Show vbModal: Try "loaded, then modal, closed by itself"
    FRest.Timer1.Enabled = True: FRest.Show vbModal: w = Screen.Width: Try "the same, then Screen"
    For i = 1 To 6
        ' (a timer or a thread closes the form while the box is there)
        FRest.Show: DoEvents
        If i <= 3 Then FRest.Timer1.Enabled = True
        mBoxes = 1
        Set t(1) = CallNew Closer(i > 3)
        Select Case i
        Case 1, 4: MsgBox "The form closes meanwhile."
        Case 2, 5: s = InputBox("The form closes meanwhile.")
        Case 3, 6: FRest.PopupMenu FRest.mnuAll
        End Select
        mBoxes = 0
        Try Choose(i, "MsgBox", "InputBox", "PopupMenu", "MsgBox", "InputBox", "PopupMenu") & ", " & IIf(i <= 3, "a timer", "a thread") & " closes the form"
        t(1).Wait
    Next
    last = Timer
    For i = 1 To 100000: w = w + Screen.TwipsPerPixelX: Next
    Print #1, "100000 times Screen: " & Format$(Timer - last, "0.000") & " s"
    Try "after that"
    ' a worker reads and computes: neither another worker nor Main waits for it
    mReady = 0: Set t(1) = CallNew Reader(1500)
    Do Until AtomicAdd(mReady, 0) = 1: Loop
    Try "a worker has read": t(1).Wait
    mReady = 0: Set t(1) = CallNew Reader(1500)
    Do Until AtomicAdd(mReady, 0) = 1: Loop
    last = Timer
    FRest.Show: Unload FRest
    If Timer - last > 1 Then mWrong = mWrong + 1: Print #1, "Main waited for a worker that has read"
    t(1).Wait: Try "and Main showed one"
    ' all at once
    mReady = 0
    For i = 1 To 6: Set t(i) = CallNew Crowd(1000): Next
    Do Until AtomicAdd(mReady, 0) = 6: Loop
    AtomicExchange mGo, 1
    Crowd 1000
    For i = 1 To 6: t(i).Wait: Next
    If mBad <> 0 Or Forms.Count <> 0 Then mWrong = mWrong + 1
    Print #1, "seven threads at once: bad " & mBad & ", forms left " & Forms.Count
    Try "after them"
    Print #1, "wrong " & mWrong
    Close #1
End Sub

Private Function FontNow() As String
    Dim f As New StdFont
    f.Bold = True
    FontNow = f.Name
End Function

' The worker gets five seconds, in which Main only computes.
Private Sub Try(ByVal Way As String)
    Dim t As Thread, first As Double
    mDone = 0
    first = Timer
    Set t = CallNew Worker()
    Do Until AtomicAdd(mDone, 0) = 1 Or Timer - first > 5: Loop
    If AtomicAdd(mDone, 0) = 0 Then mWrong = mWrong + 1: Print #1, Way & ": HANGS" Else Print #1, Way & ": good, " & Format$(Timer - first, "0.00") & " s"
    t.Wait
End Sub
