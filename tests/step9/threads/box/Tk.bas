Attribute VB_Name = "Tk"
Option Explicit
' The small test kit of all programs: checks, log, time limit, real mouse and keys (sent through the system, not SendMessage)
#If Linux Then
Private Declare Function usleep Lib "libc.so.6" (ByVal Us As Long) As Long
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XTranslateCoordinates Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Win As LongPtr, ByVal Root As LongPtr, ByVal X As Long, ByVal Y As Long, ByRef RX As Long, ByRef RY As Long, ByRef Child As LongPtr) As Long
Private Declare Function XFlush Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Sym As LongPtr) As Byte
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Scr As Long, ByVal X As Long, ByVal Y As Long, ByVal Wait As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Btn As Long, ByVal Down As Long, ByVal Wait As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Key As Long, ByVal Down As Long, ByVal Wait As LongPtr) As Long
Private mDpy As LongPtr
#Else
Private Declare Sub SleepW Lib "kernel32" Alias "Sleep" (ByVal Ms As Long)
Private Type PT
    X As Long
    Y As Long
End Type
Private Declare Function ClientToScreen Lib "user32" (ByVal Win As LongPtr, ByRef P As PT) As Long
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal D As Long, ByVal E As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal Vk As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal E As LongPtr)
Private Declare Function WindowFromPoint Lib "user32" (ByVal P As LongLong) As LongPtr
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal Win As LongPtr, ByRef Pid As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetAncestor Lib "user32" (ByVal Win As LongPtr, ByVal K As Long) As LongPtr
Private Declare Function SetWindowPos Lib "user32" (ByVal Win As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Flags As Long) As Long
#End If
Private mGate As New Mutex, mHand As New Mutex
Private mFile As Integer, mGood As Long, mBad As Long, mDone As Long, mStage As String, mName As String
Public Const kEnter As Long = 13, kEsc As Long = 27, kTab As Long = 9, kDown As Long = 40, kSpace As Long = 32, kAlt As Long = 18, kF4 As Long = 115

Public Sub TkStart(ByVal Name As String, ByVal Seconds As Long)
    mName = Name
    mFile = FreeFile
    Open App.Path & "\" & Name & ".log" For Append As #mFile
    Note "START " & Name & " main thread " & App.ThreadID
    CallNew Guard(Seconds)
End Sub

Public Sub Note(ByVal Text As String)
    SyncLock mGate
        Print #mFile, Format$(Timer, "00000.000") & " " & Text
        Flush #mFile
    End SyncLock
End Sub

Public Sub Stage(ByVal Text As String)
    SyncLock mGate
        mStage = mStage & "/" & Text
        If Len(mStage) > 300 Then mStage = Right$(mStage, 200)
    End SyncLock
End Sub

Public Sub Check(ByVal Good As Boolean, ByVal What As String)
    If Good Then
        AtomicAdd mGood, 1
    Else
        AtomicAdd mBad, 1
        Note "WRONG " & What
    End If
End Sub

Public Sub CheckIs(ByVal Got As Variant, ByVal Want As Variant, ByVal What As String)
    Check Got = Want, What & ": got <" & Got & ">, expected <" & Want & ">"
End Sub

Public Sub TkDone()
    AtomicExchange mDone, 1
    If mBad = 0 Then Note "RESULT PASS " & mGood Else Note "RESULT FAIL " & mBad & " of " & mGood + mBad
End Sub

' If the program has not reached TkDone in time it says where it was, and ends
Public Sub Guard(ByVal Seconds As Long)
    Dim i As Long
    For i = 1 To Seconds * 20
        Pause 50
        If AtomicAdd(mDone, 0) = 1 Then Exit Sub
    Next i
    Note "RESULT HANG at " & mStage
    End
End Sub

Public Sub Pause(ByVal Ms As Long)
    #If Linux Then
        usleep Ms * 1000
    #Else
        SleepW Ms
    #End If
End Sub

#If Linux Then
#Else
' Input goes only to windows of this program: other people use this computer too
Private Function Mine(ByVal Win As LongPtr) As Boolean
    Dim P As Long
    GetWindowThreadProcessId Win, P
    Mine = (P = GetCurrentProcessId())
End Function
#End If

' A real click in the window Win at pixel X, Y of its client area
Public Sub Click(ByVal Win As LongPtr, ByVal X As Long, ByVal Y As Long, Optional ByVal Button As Long = 1)
    SyncLock mHand
    #If Linux Then
        Dim RX As Long, RY As Long, C As LongPtr, PX As Long, PY As Long
        If mDpy = 0 Then mDpy = XOpenDisplay(0)
        ' (the window manager puts a new window into its frame a moment after it is there, and the frame moves it: a click that is aimed before that goes to the title)
        Do
            PX = RX: PY = RY
            XTranslateCoordinates mDpy, Win, XDefaultRootWindow(mDpy), X, Y, RX, RY, C
            If RX = PX And RY = PY Then Exit Do
            Pause 200
        Loop
        XTestFakeMotionEvent mDpy, -1, RX, RY, 0
        XFlush mDpy: Pause 30
        XTestFakeButtonEvent mDpy, IIf(Button = 1, 1, 3), 1, 0
        XFlush mDpy: Pause 30
        XTestFakeButtonEvent mDpy, IIf(Button = 1, 1, 3), 0, 0
        XFlush mDpy
        ' (it holds each press until it has brought the window to the front, and lets it go on to where the mouse is then)
        Pause 100
    #Else
        Dim P As PT
        P.X = X: P.Y = Y
        ClientToScreen Win, P
        SetWindowPos GetAncestor(Win, 2), -1, 0, 0, 0, 0, &H13    ' above every other program
        If Not Mine(WindowFromPoint(CLngLng(P.Y) * 4294967296^ + P.X)) Then
            Check False, "NOT CLICKED: the window there is not of this program": Exit Sub
        End If
        SetCursorPos P.X, P.Y: Pause 30
        mouse_event IIf(Button = 1, 2, 8), 0, 0, 0, 0: Pause 30
        mouse_event IIf(Button = 1, 4, 16), 0, 0, 0, 0
    #End If
        Pause 30
    End SyncLock
End Sub

Private Sub OneKey(ByVal Vk As Long, ByVal Down As Boolean)
    #If Linux Then
        Dim S As LongPtr
        If mDpy = 0 Then mDpy = XOpenDisplay(0)
        Select Case Vk
            Case kEnter: S = &HFF0D&
            Case kEsc: S = &HFF1B&
            Case kTab: S = &HFF09&
            Case kDown: S = &HFF54&
            Case kAlt: S = &HFFE9&
            Case kF4: S = &HFFC1&
            Case 65 To 90: S = Vk + 32
            Case Else: S = Vk
        End Select
        XTestFakeKeyEvent mDpy, XKeysymToKeycode(mDpy, S), IIf(Down, 1, 0), 0
        XFlush mDpy
    #Else
        keybd_event Vk, 0, IIf(Down, 0, 2), 0
    #End If
End Sub

Public Sub Key(ByVal Vk As Long, Optional ByVal Hold As Long = 0)
    #If Linux Then
    #Else
    Dim i As Long
    Do Until Mine(GetForegroundWindow())
        i = i + 1: Pause 20
        If i > 50 Then Check False, "NOT TYPED: another program has the keyboard": Exit Sub
    Loop
    #End If
    SyncLock mHand
        If Hold Then OneKey Hold, True: Pause 15
        OneKey Vk, True: Pause 15
        OneKey Vk, False
        If Hold Then Pause 15: OneKey Hold, False
        Pause 15
    End SyncLock
End Sub

' Small letters, digits and spaces
Public Sub TypeText(ByVal Text As String)
    Dim i As Long
    For i = 1 To Len(Text)
        Key Asc(UCase$(Mid$(Text, i, 1)))
    Next i
End Sub

Public Sub Burn(ByVal Ms As Long)
    Dim T As Double, X As Double
    T = Timer
    Do While Abs(Timer - T) * 1000 < Ms: X = X + Sqr(X + 1): Loop
End Sub

' Waits until the form with this caption is loaded and visible. Found through Forms, so it loads nothing
Public Function WaitForm(ByVal Caption As String, Optional ByVal Ms As Long = 8000) As Boolean
    Dim F As Form, T As Double
    T = Timer
    On Error Resume Next
    Do
        For Each F In Forms
            If F.Caption = Caption Then If F.Visible Then WaitForm = True: Exit Function
        Next F
        Pause 20
    Loop While (Timer - T) * 1000 < Ms
End Function
