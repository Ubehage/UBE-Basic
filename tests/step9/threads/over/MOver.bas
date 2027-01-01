Attribute VB_Name = "MOver"
' The system ends the program (a signal on Linux, the end of a session on Windows) while four threads have a form each, and one of them is in the middle of something:
' the events QueryUnload and Unload of every form run to their end before the process is gone.     Over CASE
Option Explicit
#If Linux Then
Private Declare Function usleep Lib "libc.so.6" (ByVal Us As Long) As Long
Private Declare Function getpid Lib "libc.so.6" () As Long
Private Declare Function CKill Lib "libc.so.6" Alias "kill" (ByVal Id As Long, ByVal Signal As Long) As Long
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal Display As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Display As LongPtr, ByVal Button As Long, ByVal Down As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Display As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private mDisplay As LongPtr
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
Private Declare Function GetOpenFileNameW Lib "comdlg32" (ByVal What As LongPtr) As Long
Private Declare Function FindWindowW Lib "user32" (ByVal Class As LongPtr, ByVal Title As LongPtr) As LongPtr
Private Declare Function EnumWindows Lib "user32" (ByVal Proc As LongPtr, ByVal A As LongPtr) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef Id As Long) As Long
Private Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Long
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal DX As Long, ByVal DY As Long, ByVal Data As Long, ByVal Extra As LongPtr)
#End If
Public gWay As String, gAsked As Long, gRefuse As Long, gForm(1 To 4) As FOver, gThread(1 To 4) As Long, gGate As New Mutex
Private mPen As New Mutex, mReady As Long, mGone As Long, mGood As Long, mBad As Long

Sub Main()
    Dim w() As String
    w = Split(Command$ & " ", " ")
    gWay = w(0)
    #If Linux Then
    #Else
        If gWay = "end" Then EndProcess Val(w(1)): Exit Sub
        If gWay = "shut" Then EnumWindows AddressOf ShutWindow, Val(w(1)): Exit Sub
    #End If
    Open "Over.txt" For Append As #1
    Note "== " & gWay
    CallNew Watch(40)
    CallNew HasForm(1)
    CallNew HasForm(2)
    CallNew HasForm(3)
    CallNew Ends()
    HasForm 4
End Sub

Private Sub HasForm(ByVal No As Long)
    Dim f As FOver, s As String
    Set f = New FOver
    Set gForm(No) = f
    f.No = No: f.Caption = "Over " & No
    f.Move 300 + 3900 * ((No - 1) Mod 2), 900 + 2700 * ((No - 1) \ 2)
    gThread(No) = App.ThreadID
    f.Show
    AtomicAdd mReady, 1
    Do Until AtomicAdd(mReady, 0) >= 4: DoEvents: Nap 1: Loop
    If (No = 2 And gWay = "box") Or (No = 4 And gWay = "main") Or (No <> 3 And gWay = "boxes") Then MsgBox "The box of form " & No: Check False, "the code after the box goes on"
    If No = 2 And gWay = "input" Then s = InputBox("The box of form 2"): Check False, "the code after the box goes on"
    If No = 2 And gWay = "lock" Then
        SyncLock gGate
            MsgBox "A box in a lock"
        End SyncLock
    End If
    If No = 2 And gWay = "print" Then Printer.Print "Form 2 has not ended this": MsgBox "A box in a document"
    If No = 2 And gWay = "menu" Then f.PopupMenu f.mnuAll
    If No = 2 And gWay = "call" Then Asks f
    If No = 2 And gWay = "modal" Then f.Hide: f.Show vbModal
    #If Linux Then
    #Else
        If No = 2 And gWay = "dialog" Then OpenDialog f.hWnd
    #End If
End Sub

' Form 2's thread waits for a thread that is in a box.
Private Sub Asks(ByVal F As FOver)
    Dim t As Thread
    Set t = CallNew InBox()
    t.Wait
End Sub

Sub InBox()
    MsgBox "The box of a thread without a form"
End Sub

' The last one of the four.
Public Sub UnloadDone()
    Dim i As Long
    If AtomicAdd(mGone, 1) < 4 Then Exit Sub
    Check gAsked = 4, "forms that were asked: " & gAsked
    Check True, ""
    For i = 1 To 4: Set gForm(i) = Nothing: Next
    Note "good " & mGood & ", wrong " & mBad
End Sub

Sub Ends()
    Dim i As Long, n As Long
    Do Until AtomicAdd(mReady, 0) >= 4: Nap 10: Loop
    Nap 1000
    If gWay = "drag" Then Drag
    Note "the system ends the program"
    #If Linux Then
        CKill getpid(), 15
    #Else
        Select Case gWay
        Case "kill": Shell "taskkill /PID " & GetCurrentProcessId(), vbHide
        Case "refuse"
            ' (form 3 says no: all four go on, with their timers, and answer other threads)
            gRefuse = 1
            Shell "taskkill /PID " & GetCurrentProcessId(), vbHide
            Nap 2000
            Check gAsked >= 1, "no form was asked"
            For i = 1 To 4: n = gForm(i).Ticks: Nap 300: Check gForm(i).Ticks > n + 1, "the timer of form " & i & " goes on": Next
            Note "form 3 said no"
            gRefuse = 0: gAsked = 0
            Shell "taskkill /PID " & GetCurrentProcessId(), vbHide
        ' (not with Shell itself: it waits up to 10 seconds until a program with windows is ready for the user, and this one never is)
        Case "close": Shell "cmd /c start """" """ & App.Path & "\" & App.EXEName & ".exe"" shut " & GetCurrentProcessId(), vbHide
        Case Else: Shell "cmd /c start """" """ & App.Path & "\" & App.EXEName & ".exe"" end " & GetCurrentProcessId(), vbHide
        End Select
    #End If
End Sub

' The user holds form 2 by its title.
Private Sub Drag()
    Dim x As Long, y As Long, i As Long
    x = (4200 + 1500) / Screen.TwipsPerPixelX: y = 900 / Screen.TwipsPerPixelY + 12
    #If Linux Then
        mDisplay = XOpenDisplay(0)
        XTestFakeMotionEvent mDisplay, -1, x, y, 0: XFlush mDisplay: Nap 200
        XTestFakeButtonEvent mDisplay, 1, 1, 0: XFlush mDisplay: Nap 100
        For i = 1 To 20: XTestFakeMotionEvent mDisplay, -1, x + i, y + i, 0: XFlush mDisplay: Nap 10: Next
    #Else
        SetCursorPos x, y: Nap 200
        mouse_event 2, 0, 0, 0, 0
        For i = 1 To 20: SetCursorPos x + i, y + i: Nap 10: Next
    #End If
    Nap 300
End Sub

Sub ClosesBox()
    Nap 700
    #If Linux Then
        SendKeys "{ENTER}"
    #Else
        ' (the box gets it also when another program is in front)
        PostMessageW FindWindowW(StrPtr("#32770"), StrPtr("Over")), 16, 0, 0
    #End If
End Sub

#If Linux Then
#Else
' WM_CLOSE to every window of the program, the hidden ones too, as some tools do to end a program.
Private Function ShutWindow(ByVal hWnd As LongPtr, ByVal Id As LongPtr) As Long
    Dim p As Long
    ShutWindow = 1
    GetWindowThreadProcessId hWnd, p
    If p = Id Then PostMessageW hWnd, 16, 0, 0
End Function

Private Sub OpenDialog(ByVal Owner As LongPtr)
    Dim a(0 To 18) As LongLong, s As String             ' OPENFILENAMEW, 152 bytes
    s = String$(500, 0)
    CopyLong a(0), 152
    a(1) = Owner
    a(6) = StrPtr(s)
    CopyLong a(7), 500
    GetOpenFileNameW VarPtr(a(0))
End Sub

Private Sub CopyLong(ByRef Place As LongLong, ByVal Value As Long)
    Place = Value
End Sub

' What Windows does at the end of a session, for one program: through the Restart Manager.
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
        If AtomicAdd(mGone, 0) >= 4 Then Exit Sub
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

' (the system's pause: no thread does anything for others in it)
Public Sub Nap(ByVal Milliseconds As Long)
    #If Linux Then
        usleep Milliseconds * 1000
    #Else
        SleepW Milliseconds
    #End If
End Sub
