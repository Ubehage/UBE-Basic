Attribute VB_Name = "Rests"
' Main has used the windows and computes: a worker's first form, one of GTK, must not wait for it. And a box that Main shows while a timer or a thread closes its
' form of GTK. GTK stays on the thread that started it, so each case is a run of its own: Rests.exe starts itself with the number of the case, and writes
' rests.txt, which must end with "wrong 0". "show": Main's box beside a worker's form, for a picture.
Option Explicit
Private Const ALL As Long = 23
Private mDone As Long, mBoxes As Long, mWrong As Long
Public Ticks As Long

' A form of its own, which has to live while Main computes.
Sub Worker()
    Dim i As Long
    On Error GoTo bad
    Load GBox
    GBox.Caption = "a worker's"
    GBox.Show
    GBox.Text1.Text = "text"
    If GBox.Text1.Text <> "text" Or Forms.Count <> 1 Then mWrong = mWrong + 1: Say "WRONG text or Forms.Count " & Forms.Count
    For i = 1 To 20: Nap 100: If Ticks > 0 Then Exit For
    Next
    If Ticks = 0 Then mWrong = mWrong + 1: Say "WRONG its timer stands still"
    Unload GBox
    AtomicExchange mDone, 1
    Exit Sub
bad:
    mWrong = mWrong + 1: Say "WRONG error " & Err.Number & " " & Err.Description
    AtomicExchange mDone, 1
End Sub

' Closes Main's form while Main shows a box, then the box.
Sub Closer(ByVal ByThread As Boolean, ByVal OfGtk As Boolean)
    If ByThread Then
        Nap 700
        If OfGtk Then Unload GBox Else Unload FBox
    End If
    Nap 1200
    If AtomicAdd(mBoxes, 0) = 1 Then SendKeys "{ESC}"
End Sub

Sub Nap(ByVal Milliseconds As Long)
    Dim first As Double
    first = Timer
    Do Until Timer - first > Milliseconds / 1000: Loop
End Sub

Private Sub Say(ByVal Text As String)
    Dim n As Integer
    n = FreeFile
    Open "rests.txt" For Append As #n
    Print #n, Text
    Close #n
End Sub

Private Function NameOf(ByVal Which As Long) As String
    NameOf = Choose(Which, "nothing", "Screen", "Forms.Count", "an error in Forms", "Printer", "a form of GTK that is made and not loaded", "a form shown and closed", _
        "a modal form that closes itself", "", "", "", "", "", "", "", "", "", "", "", "", "a form of GTK shown and closed", "a modal form of GTK that closes itself", "MsgBox without a form")
    If Which > 8 And Which < 21 Then NameOf = Choose((Which - 9) Mod 3 + 1, "MsgBox", "InputBox", "PopupMenu") & ", " & _
        IIf(((Which - 9) Mod 6) < 3, "a timer", "a thread") & " closes the form" & IIf(Which > 14, " of GTK", "")
End Function

' What Main does with windows. After it, it has none.
Private Sub Does(ByVal Which As Long)
    Dim w As Single, n As Long, s As String, f As GBox, t As Thread, k As Long
    Select Case Which
    Case 2: w = Screen.Width
    Case 3: n = Forms.Count
    Case 4, 5
        On Error Resume Next
        If Which = 4 Then s = Forms(5).Name Else s = Printer.DeviceName
        On Error GoTo 0
    Case 6: Set f = New GBox: f.Note = "x": Set f = Nothing
    Case 7: FBox.Show: Unload FBox
    Case 8: FBox.Timer1.Enabled = True: FBox.Show vbModal
    Case 9 To 20
        k = (Which - 9) Mod 6
        If Which > 14 Then
            GBox.Show: DoEvents
            If k < 3 Then GBox.Timer1.Enabled = True
        Else
            FBox.Show: DoEvents
            If k < 3 Then FBox.Timer1.Enabled = True
        End If
        AtomicExchange mBoxes, 1
        Set t = CallNew Closer(k > 2, Which > 14)
        Select Case k Mod 3
        Case 0: MsgBox "The form closes meanwhile."
        Case 1: s = InputBox("The form closes meanwhile.")
        Case 2: If Which > 14 Then GBox.PopupMenu GBox.mnuAll Else FBox.PopupMenu FBox.mnuAll
        End Select
        AtomicExchange mBoxes, 0
        t.Wait
    Case 21: GBox.Show: Unload GBox
    Case 22: GBox.Timer1.Enabled = True: GBox.Show vbModal
    Case 23
        AtomicExchange mBoxes, 1
        Set t = CallNew Closer(False, False)
        MsgBox "No form at all."
        AtomicExchange mBoxes, 0
        t.Wait
    End Select
End Sub

Private Sub Case_(ByVal Which As Long)
    Dim t As Thread, first As Double, own As Boolean
    Does Which
    ' (Main started GTK: a worker's form has to wait until Main turns to it, as GTK works on one thread only)
    own = Which >= 15 And Which <= 22
    Ticks = 0
    first = Timer
    Set t = CallNew Worker()
    Do Until AtomicAdd(mDone, 0) = 1 Or Timer - first > IIf(own, 0.3, 8): Loop
    If own Then
        Do Until AtomicAdd(mDone, 0) = 1 Or Timer - first > 8: DoEvents: Loop
    End If
    If AtomicAdd(mDone, 0) = 0 Then
        Say NameOf(Which) & ": HANGS": Say "end 1"
        End
    End If
    t.Wait
    ' (and Main's own one after it, wherever GTK lives now)
    GBox.Show: DoEvents
    GBox.Text1.Text = "Main's"
    If GBox.Text1.Text <> "Main's" Or Forms.Count <> 1 Then mWrong = mWrong + 1: Say "WRONG Main's form, Forms.Count " & Forms.Count
    Unload GBox
    If Forms.Count <> 0 Then mWrong = mWrong + 1: Say "WRONG a form is left"
    Say NameOf(Which) & IIf(mWrong = 0, ": good", ": WRONG")
    Say "end " & mWrong
End Sub

' How many cases have ended, and of them how many were wrong.
Private Sub Ended(ByRef Count As Long, ByRef Wrong As Long)
    Dim s As String, n As Integer
    Count = 0: Wrong = 0
    n = FreeFile
    Open "rests.txt" For Input As #n
    Do Until EOF(n)
        Line Input #n, s
        If Left$(s, 4) = "end " Then Count = Count + 1: If s <> "end 0" Then Wrong = Wrong + 1
    Loop
    Close #n
End Sub

Sub Main()
    Dim i As Long, n As Long, bad As Long, late As Long, first As Double, me_ As String, t As Thread
    If Command$ = "show" Then
        w_ Screen.Width
        Set t = CallNew Shown()
        Nap 1000
        MsgBox "Main's box: the form behind it is a worker's."
        Exit Sub
    End If
    If Command$ <> "" Then Case_ CLng(Command$): Exit Sub
    Open "rests.txt" For Output As #1
    Close #1
    me_ = App.Path
    me_ = me_ & IIf(InStr(me_, "\") > 0, "\", "/") & App.EXEName & " "
    For i = 1 To ALL
        Shell """" & Left$(me_, Len(me_) - 1) & """ " & i, vbNormalFocus
        first = Timer
        Do
            Nap 100
            Ended n, bad
        Loop Until n = i - late Or Timer - first > 20
        If n < i - late Then late = late + 1: Say NameOf(i) & ": it does not end"
    Next
    Say "wrong " & bad + late
End Sub

Private Sub w_(ByVal Width As Single)
End Sub

Sub Shown()
    GBox.Text1.Text = "a worker's"
    GBox.Show
End Sub
