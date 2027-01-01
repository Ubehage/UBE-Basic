Attribute VB_Name = "MMixes"
' Forms that GTK draws and forms with a UserControl, each on a thread of its own: SyncLock, Paint, uses in both directions at once, and the end of the program by the system.
' Mixes CASE:  locks, paint, both, circle | none (the session ends; a signal on Linux), box, lock, one and kill (taskkill), refuse, close, hidden
Option Explicit
#If Linux Then
Private Declare Function usleep Lib "libc.so.6" (ByVal Us As Long) As Long
Private Declare Function getpid Lib "libc.so.6" () As Long
Private Declare Function CKill Lib "libc.so.6" Alias "kill" (ByVal Id As Long, ByVal Signal As Long) As Long
#Else
Private Declare Sub SleepW Lib "kernel32" Alias "Sleep" (ByVal Ms As Long)
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal Access As Long, ByVal Inherit As Long, ByVal Id As Long) As LongPtr
Private Declare Function GetProcessTimes Lib "kernel32" (ByVal Process As LongPtr, ByVal Made As LongPtr, ByVal Gone As LongPtr, ByVal Kernel As LongPtr, ByVal User As LongPtr) As Long
Private Declare Function RmStartSession Lib "rstrtmgr" (ByVal Session As LongPtr, ByVal Flags As Long, ByVal Key As LongPtr) As Long
Private Declare Function RmRegisterResources Lib "rstrtmgr" (ByVal Session As Long, ByVal Files As Long, ByVal Names As LongPtr, ByVal Programs As Long, ByVal P As LongPtr, ByVal Services As Long, ByVal S As LongPtr) As Long
Private Declare Function RmShutdown Lib "rstrtmgr" (ByVal Session As Long, ByVal Flags As Long, ByVal Tell As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal To_ As LongPtr, ByVal From As LongPtr, ByVal Bytes As LongPtr)
Private Declare Function RmEndSession Lib "rstrtmgr" (ByVal Session As Long) As Long
Private Declare Function EnumWindows Lib "user32" (ByVal Proc As LongPtr, ByVal A As LongPtr) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef Id As Long) As Long
Private Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Long
#End If
Public gWay As String, gRefuse As Long, gHolds As Long, gGtk(1 To 4) As GMix, gOwn(1 To 4) As FMix, gThread(1 To 4) As Long, gGate As New Mutex
Private mPen As New Mutex, mReady As Long, mGone As Long, mGood As Long, mBad As Long, mAsked As Long, mOver As Long, mForms As Long

Sub Main()
    Dim w() As String, t As Thread
    w = Split(Command$ & " ", " ")
    gWay = w(0)
    #If Linux Then
    #Else
        If gWay = "end" Then EndProcess Val(w(1)): Exit Sub
        If gWay = "shut" Then EnumWindows AddressOf ShutWindow, Val(w(1)): Exit Sub
    #End If
    Open "Mixes.txt" For Append As #1
    Note "== " & gWay
    mForms = IIf(gWay = "one", 1, 4)
    CallNew Watch(50)
    Select Case gWay
    Case "locks", "paint", "both", "circle"
        ' (form 1 is GTK's and Main's, form 2 has the UserControl and is a worker's)
        Set t = CallNew HasForm(2)
        MakeForm 1
        Do Until AtomicAdd(mReady, 0) >= 2: DoEvents: Nap 1: Loop
        Select Case gWay
        Case "locks": Locks
        Case "paint": PaintWaits
        Case Else: Both
        End Select
        mOver = 1
        t.Wait
        Unload gGtk(1)
        Set gGtk(1) = Nothing: Set gOwn(2) = Nothing
        AtomicAdd mGone, 4
        Note "good " & mGood & ", wrong " & mBad
    Case "one"
        CallNew Ends()
        HasForm 1
    Case Else
        CallNew HasForm(1)
        CallNew HasForm(2)
        CallNew HasForm(3)
        CallNew Ends()
        HasForm 4
    End Select
End Sub

Private Sub MakeForm(ByVal No As Long)
    gThread(No) = App.ThreadID
    If No Mod 2 = 1 Then
        Set gGtk(No) = New GMix
        gGtk(No).No = No: gGtk(No).Caption = "GTK " & No
        gGtk(No).Move 300, 600 + 1300 * (No - 1)
        gGtk(No).Show
        If gWay = "hidden" And No = 3 Then gGtk(No).Hide
    Else
        Set gOwn(No) = New FMix
        gOwn(No).No = No: gOwn(No).Caption = "Own " & No
        gOwn(No).Move 4500, 600 + 1300 * (No - 2)
        gOwn(No).Show
    End If
    AtomicAdd mReady, 1
End Sub

Private Sub HasForm(ByVal No As Long)
    MakeForm No
    Select Case gWay
    Case "locks", "paint", "both", "circle"
        If gWay = "both" Or gWay = "circle" Then
            Do Until AtomicAdd(mReady, 0) >= 2: DoEvents: Nap 1: Loop
            UsesGtk
        End If
        Do Until AtomicAdd(mOver, 0) <> 0: DoEvents: Nap 1: Loop
        Unload gOwn(No)
        Exit Sub
    End Select
    Do Until AtomicAdd(mReady, 0) >= mForms: DoEvents: Nap 1: Loop
    If gWay = "box" And No = 1 Then MsgBox "The box of form 1": Check False, "the code after the box goes on"
    If gWay = "lock" And No = 3 Then
        SyncLock gGate
            MsgBox "A box in a lock"
        End SyncLock
    End If
End Sub

' ---- SyncLock

' A worker has the lock and writes into the form, whose Change event wants the lock too; and the form's own thread has it while it does the same with the other form.
Private Sub Locks()
    Dim t As Thread, i As Long, was As Long
    For i = 1 To 100
        was = gGtk(1).Changes
        Set t = CallNew InLock(i)
        t.Wait
        Check gGtk(1).Changes = was + 1, "Change came while a worker had the lock"
        was = gOwn(2).Turns
        SyncLock gGate
            gOwn(2).Dial1.Value = "main " & i
            Check gOwn(2).Turns = was + 1, "the UserControl's event came while Main had the lock"
        End SyncLock
        ' (both want it at the same time)
        Set t = CallNew InLock(-i)
        SyncLock gGate
            gOwn(2).Dial1.Value = "again " & i
            gGtk(1).Text1.Text = "main " & i
        End SyncLock
        t.Wait
        DoEvents
    Next
End Sub

Private Sub InLock(ByVal I As Long)
    SyncLock gGate
        gGtk(1).Text1.Text = "worker " & I
        Check gGtk(1).Text1.Text = "worker " & I, "the text that was written in the lock"
    End SyncLock
End Sub

' Main waits in a SyncLock, and a worker makes its picture box dirty: Paint comes when the lock is free.
Private Sub PaintWaits()
    Dim t As Thread, i As Long, was As Long, d As Double
    Turn 0.5
    For i = 1 To 10
        SyncLock gGate
            was = gGtk(1).Paints
            gHolds = 1
            Set t = CallNew Resizes(2 * i)
            t.Wait
            gHolds = 0
            Check gGtk(1).Paints = was, "no Paint in the lock"
        End SyncLock
        d = Timer
        Do Until gGtk(1).Paints > was Or Timer - d > 3: DoEvents: Loop
        Check gGtk(1).Paints > was, "Paint came after the lock, round " & i
        ' (without a lock it comes during the wait)
        Turn 0.2
        was = gGtk(1).Paints
        Set t = CallNew Resizes(2 * i + 1)
        t.Wait
        Check gGtk(1).Paints > was, "Paint came during a wait without a lock, round " & i
        Turn 0.2
    Next
End Sub

Private Sub Resizes(ByVal I As Long)
    gGtk(1).Pic.Width = 1500 + 300 * (I Mod 2)
    gGtk(1).Pic.BackColor = IIf(I Mod 2, vbGreen, vbYellow)
    Nap 200
    gGtk(1).Label1.Caption = "round " & I
End Sub

Private Sub Turn(ByVal Seconds As Double)
    Dim d As Double
    d = Timer
    Do While Timer - d < Seconds: DoEvents: Nap 1: Loop
End Sub

' ---- two threads use each other's forms at the same time

Private Sub Both()
    Dim i As Long, c As Object, n As Long
    For i = 1 To 200
        gOwn(2).Dial1.Value = "main " & i
        gOwn(2).Caption = "Own, by GTK's thread " & i
        n = 0
        For Each c In gOwn(2).Controls: n = n + 1: Next
        Check n = 2, "the controls of the other form"
        If i Mod 20 = 0 Then DoEvents
    Next
    Check gOwn(2).Dial1.Value <> "", "the value of the UserControl"
End Sub

Private Sub UsesGtk()
    Dim i As Long, c As Object, n As Long
    For i = 1 To 200
        gGtk(1).Text1.Text = "worker " & i
        gGtk(1).Caption = "GTK, by the other thread " & i
        n = 0
        For Each c In gGtk(1).Controls: n = n + 1: Next
        Check n = 4, "the controls of the GtkForm"
        If i Mod 20 = 0 Then DoEvents
    Next
    Check gGtk(1).Changes >= 200, "the Change events"
End Sub

' ---- the end

Public Sub Asked(ByVal No As Long, ByVal Mode As Long)
    If mOver <> 0 Then Exit Sub
    Note "form " & No & " is asked, mode " & Mode
    Check gThread(No) = App.ThreadID, "form " & No & " is asked on its own thread"
    AtomicAdd mAsked, 1
End Sub

Public Sub Gone(ByVal No As Long)
    If mOver <> 0 Then Exit Sub
    Check gThread(No) = App.ThreadID, "form " & No & " is unloaded on its own thread"
    Nap 50 * No
    SyncLock gGate
        Nap 10
    End SyncLock
    Note "form " & No & " is done"
    If AtomicAdd(mGone, 1) < mForms Then Exit Sub
    Check mAsked >= mForms, "forms that were asked: " & mAsked
    Note "good " & mGood & ", wrong " & mBad
End Sub

Private Function TicksOf(ByVal No As Long) As Long
    If No Mod 2 = 1 Then TicksOf = gGtk(No).Ticks Else TicksOf = gOwn(No).Ticks
End Function

Private Sub Ends()
    Dim i As Long, n As Long
    Do Until AtomicAdd(mReady, 0) >= mForms: Nap 10: Loop
    Nap 1500
    Note "the system ends the program"
    #If Linux Then
        If gWay = "refuse" Then
            gRefuse = 1
            CKill getpid(), 15
            Nap 1500
            Check mAsked >= 1, "no form was asked"
            For i = 1 To 4: n = TicksOf(i): Nap 300: Check TicksOf(i) > n + 1, "the timer of form " & i & " goes on": Next
            Check AtomicAdd(mGone, 0) = 0, "a form was unloaded though form 3 said no"
            gRefuse = 0: mAsked = 0
        End If
        CKill getpid(), 15
    #Else
        Select Case gWay
        Case "one", "kill", "hidden": Shell "taskkill /PID " & GetCurrentProcessId(), vbHide
        Case "refuse"
            ' (form 3 says no; taskkill also sends WM_CLOSE to each window, and the others agree to that)
            gRefuse = 1
            Shell "taskkill /PID " & GetCurrentProcessId(), vbHide
            Nap 2000
            Check mAsked >= 1, "no form was asked"
            For i = 1 To 4: n = TicksOf(i): Nap 300: Check TicksOf(i) > n + 1, "the timer of form " & i & " goes on": Next
            Check AtomicAdd(mGone, 0) = 0, "a form was unloaded though form 3 said no"
            gRefuse = 0: mAsked = 0
            Shell "taskkill /PID " & GetCurrentProcessId(), vbHide
        Case "close": Shell "cmd /c start """" """ & App.Path & "\" & App.EXEName & ".exe"" shut " & GetCurrentProcessId(), vbHide
        Case Else: Shell "cmd /c start """" """ & App.Path & "\" & App.EXEName & ".exe"" end " & GetCurrentProcessId(), vbHide
        End Select
    #End If
End Sub

#If Linux Then
#Else
Private Function ShutWindow(ByVal hWnd As LongPtr, ByVal Id As LongPtr) As Long
    Dim p As Long
    ShutWindow = 1
    GetWindowThreadProcessId hWnd, p
    If p = Id Then PostMessageW hWnd, 16, 0, 0
End Function

Private Sub EndProcess(ByVal Id As Long)
    Dim h As Long, key As String, p(0 To 1) As LongLong, t(0 To 3) As LongLong, made As LongLong, k As Long
    key = String$(40, 0)
    GetProcessTimes OpenProcess(&H1000, 0, Id), VarPtr(made), VarPtr(t(0)), VarPtr(t(1)), VarPtr(t(2))
    CopyMemory VarPtr(p(0)), VarPtr(Id), 4               ' RM_UNIQUE_PROCESS: the number, then a FILETIME, 12 bytes
    CopyMemory VarPtr(p(0)) + 4, VarPtr(made), 8
    k = RmStartSession(VarPtr(h), 0, StrPtr(key))
    k = RmRegisterResources(h, 0, 0, 1, VarPtr(p(0)), 0, 0)
    k = RmShutdown(h, 0, 0)
    k = RmEndSession(h)
End Sub
#End If

Private Sub Watch(ByVal Seconds As Long)
    Dim i As Long
    For i = 1 To Seconds * 20
        Nap 50
        If AtomicAdd(mGone, 0) >= mForms Then Exit Sub
    Next
    Note "HANGS, wrong " & mBad + 1
    App.ExitCode = 3
    End
End Sub

Public Sub Note(ByVal Text As String)
    SyncLock mPen
        Print #1, Text
        Flush #1
    End SyncLock
End Sub

Public Sub Check(ByVal Good As Boolean, ByVal What As String)
    If Good Then AtomicAdd mGood, 1 Else AtomicAdd mBad, 1: Note "WRONG: " & What
End Sub

Public Sub Nap(ByVal Milliseconds As Long)
    #If Linux Then
        usleep Milliseconds * 1000
    #Else
        SleepW Milliseconds
    #End If
End Sub
