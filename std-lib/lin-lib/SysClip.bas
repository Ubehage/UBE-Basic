Attribute VB_Name = "SysClip"
' The clipboard as X11 has it, for the class Clipboard: the selection CLIPBOARD. Its content stays in the program that wrote it, which gives
' it to the others when they ask. So that this works while the program is busy, and in programs without forms, a thread with a connection of
' its own does it, from the first use of the clipboard on. The program's threads give it one job at a time and wait until it is done; it
' has an end soon in every case. When the program ends, the desktop's clipboard manager takes the content over, if there is one.
' Values and formats: Transfers.bas, ClipFormats.bas; how X passes them on: XSelection.cls.
Option Explicit

Private Declare Function CPoll Lib "libc.so.6" Alias "poll" (ByVal Fds As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Function eventfd Lib "libc.so.6" (ByVal Start As Long, ByVal Flags As Long) As Long
Private Declare Function CRead Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function CWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr

Private Enum Jobs
    NoJob
    IsThere                       ' whether there is something in the format mCode
    GetIt                         ' its bytes; mCode 0: the first picture
    PutIt                         ' the block mBlock becomes the content in that format; 0: it is emptied
    HandOver
End Enum

Private mGate As Long             ' whose turn it is: 0 nobody's, 1 a thread's, 2 a thread's and others may wait
Private mDone As Long             ' 1 when the job is done, or the thread is ready
Private mWakeFd As Long
Private mDpy As LongLong          ' the thread's connection, 0 when there is none
Private mClip As ClipOwner

' the job
Private mJob As Jobs
Private mCode As Long
Private mBlock As LongLong
Private mSize As LongLong
Private mName As String           ' the target it came as; "" when it is this program's own
Private mFailed As Boolean        ' no answer from the owner, or no X server

' ---------------------------------------------------------------- for the class Clipboard

' (Nobody can hold it open on X11: nothing to do before and after.)
Public Sub ClipOpen()
End Sub

' Empties it: this program has it now, and there is nothing in it.
Public Sub ClipEmpty()
    Dim p As LongLong
    Ask PutIt, 0, p, 0
End Sub

Public Sub ClipClose()
End Sub

' Puts Value (a String or a picture) there; what another program wrote goes away.
Public Sub ClipSet(ByVal Value As Variant, ByVal Code As Long)
    Dim p As LongLong, n As LongLong
    p = Packed(Value, Code, n)
    Ask PutIt, Code, p, n
End Sub

' The same for a text (without the code for pictures).
Public Sub ClipSetText(ByVal Text As String)
    Ask PutIt, 13, BlockOf(StrPtr(Text), LenB(Text)), LenB(Text)
End Sub

' (as Windows, nothing is there when the clipboard cannot be had)
Public Function ClipHas(ByVal Code As Long) As Boolean
    Dim p As LongLong, n As LongLong, name As String
    Select Case Code
    Case 0: Exit Function
    Case 1, 7, 16: Code = 13                              ' the forms that Windows makes of a text and of a bitmap
    Case 2, 17: Code = 8
    End Select
    If Asked(IsThere, Code, p, n, name) Then ClipHas = Code <> 0
End Function

Public Function ClipText(ByVal Code As Long) As String
    Dim p As LongLong, n As LongLong, name As String
    If Code = 1 Then Code = 13
    name = Ask(GetIt, Code, p, n)
    If p <> 0 Then ClipText = UnpackedData(p, n, Code, name): MemFree p
End Function

' A picture; Code 0 is the first format there is one in. Nothing when there is none.
Public Function ClipPicture(ByVal Code As Long) As StdPicture
    Dim p As LongLong, n As LongLong, name As String
    If Code = 2 Then Code = 8
    name = Ask(GetIt, Code, p, n)
    If p = 0 Then Exit Function
    On Error GoTo Failed
    Set ClipPicture = Unpacked(p, n, Code, name)
    MemFree p
    Exit Function
Failed:
    MemFree p
    Err.Raise Err.Number, , Err.Description
End Function

' ---------------------------------------------------------------- the program's threads

' Has the clipboard's thread do a job; gives the target that data came as. Error 521 when it could not be done.
Private Function Ask(ByVal Job As Jobs, ByRef Code As Long, ByRef Block As LongLong, ByRef Size As LongLong) As String
    If Not Asked(Job, Code, Block, Size, Ask) Then FormError 521
End Function

Private Function Asked(ByVal Job As Jobs, ByRef Code As Long, ByRef Block As LongLong, ByRef Size As LongLong, ByRef Name As String) As Boolean
    If AtomicCompareExchange(mGate, 1, 0) <> 0 Then
        Do While AtomicExchange(mGate, 2) <> 0: SysWaitWhile VarPtr(mGate), 2, -1: Loop
    End If
    If mDpy = 0 Then Begin
    If mDpy <> 0 Then
        mCode = Code: mBlock = Block: mSize = Size: mName = ""
        Run Job
        Code = mCode: Block = mBlock: Size = mSize: Name = mName
        Asked = Not mFailed
    ElseIf Block <> 0 Then
        MemFree Block
        Block = 0
    End If
    If AtomicExchange(mGate, 0) = 2 Then SysWakeOne VarPtr(mGate)
End Function

Private Sub Run(ByVal Job As Jobs)
    Dim one As LongLong
    mFailed = False
    mDone = 0
    AtomicExchange mJob, Job
    one = 1
    CWrite mWakeFd, VarPtr(one), 8
    SysWaitWhile VarPtr(mDone), 0, -1
End Sub

' Starts the thread, and waits until it has its connection or none is to be had.
Private Sub Begin()
    XLib.XInitThreads
    If mWakeFd = 0 Then mWakeFd = eventfd(0, &H80800)     ' EFD_NONBLOCK, EFD_CLOEXEC
    mDone = 0
    If SysThreadCreate(AddressOf ClipThread, 0) <> 0 Then SysWaitWhile VarPtr(mDone), 0, -1
    ClipAtEnd = AddressOf ClipEnd
End Sub

' The end of the program (Runtime.ClipAtEnd holds its address).
Public Function ClipEnd() As Long
    If mDpy = 0 Then Exit Function
    mClip.Halt                                            ' (a thread that reads something large does not hold it up)
    If Not TurnComes() Then Exit Function
    If mDpy <> 0 Then Run HandOver
End Function

' Takes the turn, unless another thread still has it after a second.
Private Function TurnComes() As Boolean
    Dim last As LongLong
    last = SysMilliseconds() + 1000
    Do While AtomicExchange(mGate, 2) <> 0
        If SysMilliseconds() >= last Then Exit Function
        SysWaitWhile VarPtr(mGate), 2, 100
    Loop
    TurnComes = True
End Function

' ---------------------------------------------------------------- the clipboard's thread

Private Sub Finish()
    AtomicExchange mDone, 1
    SysWakeAll VarPtr(mDone)
End Sub

Public Function ClipThread(ByVal Unused As LongLong) As LongLong
    Dim d As LongLong, w As LongLong
    If ProjectCarried Then d = XLib.XOpened() Else d = XLib.XOpenDisplay(0)
    If d = 0 Then Finish: Exit Function
    XLib.XSetErrorHandler AddressOf XServer.XFailed
    XLib.XSetIOErrorHandler AddressOf ClipLost
    w = XLib.XCreateWindow(d, XLib.XRootWindow(d, XLib.XDefaultScreen(d)), -10, -10, 1, 1, 0, 0, 2, 0, 0, 0)       ' InputOnly, never shown
    XLib.XSelectInput d, w, &H400000                      ' PropertyChangeMask
    Set mClip = New ClipOwner
    mClip.Start d, w, "CLIPBOARD"
    mDpy = d
    Finish
    Do
        Pump -1
        If AtomicAdd(mJob, 0) <> NoJob Then
            Work mJob
            mJob = NoJob
            Finish
        End If
    Loop
End Function

' X tells that the server is gone, and ends the program when this returns. The clipboard's thread stops here for good instead: the program
' may have no other use for the server, and the next job tries to begin anew.
Public Function ClipLost(ByVal D As LongLong) As Long
    If D <> mDpy Then SysExit 1
    mDpy = 0
    mFailed = True
    mJob = NoJob
    Finish
    Do: CPoll 0, 0, -1: Loop
End Function

' Deals with what X tells, once there is something, or after Milliseconds (-1: no limit). A new job ends the waiting too.
Public Sub Pump(ByVal Milliseconds As Long)
    Dim e(0 To 23) As LongLong, f(0 To 1) As LongLong, n As LongLong, rest As Long
    rest = mClip.Tidy()
    If rest < 0 Or (Milliseconds >= 0 And Milliseconds < rest) Then rest = Milliseconds
    If XLib.XPending(mDpy) = 0 Then
        MemLong(VarPtr(f(0))) = XLib.XConnectionNumber(mDpy): MemLong(VarPtr(f(0)) + 4) = 1         ' POLLIN
        MemLong(VarPtr(f(1))) = mWakeFd: MemLong(VarPtr(f(1)) + 4) = 1
        CPoll VarPtr(f(0)), 2, rest
        CRead mWakeFd, VarPtr(n), 8
    End If
    Do While XLib.XPending(mDpy) > 0
        XLib.XNextEvent mDpy, VarPtr(e(0))
        mClip.OnEvent VarPtr(e(0))
        If (e(0) And &H7FFFFFFF) = 29 Then If Not mClip.IsOwner() Then mClip.Clear                  ' SelectionClear: another program wrote
    Loop
End Sub

Private Sub Work(ByVal Job As Jobs)
    On Error GoTo Failed
    Select Case Job
    Case IsThere, GetIt
        If mClip.IsOwner() Then ReadOwn Job = GetIt Else ReadOther Job = GetIt
    Case PutIt
        If Not mClip.IsOwner() Or mBlock = 0 Then
            mClip.Clear
            If Not mClip.Own(TimeNow()) Then FormError 521
        End If
        If mBlock <> 0 Then mClip.Add mCode, mBlock, mSize
    Case HandOver
        If mClip.CodeCount > 0 Then If mClip.IsOwner() Then mClip.Save
    End Select
    Exit Sub
Failed:
    ErrClear
    mFailed = True
End Sub

' The format mCode stands in the format there is: itself, or the other kind of metafile; for 0 any picture.
Private Function Stands(ByVal Code As Long) As Boolean
    If mCode = 0 Then Stands = IsPictureFormat(Code) Else Stands = (Code = mCode Or (mCode = 17 - Code And (Code = 3 Or Code = 14)))
End Function

' From what this program wrote itself. mCode becomes the format that is there, 0 when there is none.
Private Sub ReadOwn(ByVal Wanted As Boolean)
    Dim i As Long, code As Long
    For i = 0 To mClip.CodeCount - 1
        code = mClip.CodeAt(i)
        If Stands(code) Then
            mCode = code
            If Wanted Then mBlock = mClip.BytesOf(code, mSize)
            Exit Sub
        End If
    Next
    mCode = 0
End Sub

' From another program.
Private Sub ReadOther(ByVal Wanted As Boolean)
    Dim v() As LongLong, n As Long, i As Long, name As String, tries As Boolean
    n = mClip.ReadTargets(0, v)
    If n < 0 Then mFailed = True: Exit Sub
    If mCode = 0 Then
        ' the first picture in its order
        For i = 0 To n - 1
            If mClip.Fits(v(i), 8) Then mCode = 8
            If mClip.Fits(v(i), 3) Then mCode = 3
            If mClip.Fits(v(i), 14) Then mCode = 14
            If mCode <> 0 Then Exit For
        Next
    End If
    If mCode <> 0 Then name = mClip.BestFor(mCode, v, n)
    If name = "" And (mCode = 3 Or mCode = 14) Then
        name = mClip.BestFor(17 - mCode, v, n)
        If name <> "" Then mCode = 17 - mCode
    End If
    If name = "" And mCode = 13 And n = 0 Then name = "STRING": tries = True   ' (a very old program does not know TARGETS)
    If name = "" Then mCode = 0: Exit Sub
    If Not Wanted And Not tries Then Exit Sub
    mName = name
    Select Case mClip.Read(mClip.AtomOf(name), 0, 5000, mBlock, mSize)
    Case 0: mFailed = True
    Case 2: mCode = 0
    End Select
    If Not Wanted And mBlock <> 0 Then MemFree mBlock: mBlock = 0
End Sub

' X's time now: that of a change of a property.
Private Function TimeNow() As LongLong
    Dim e(0 To 23) As LongLong, a As LongLong
    a = mClip.AtomOf("_UBE_TIME")
    XLib.XChangeProperty mDpy, mClip.Window, a, 19, 32, 0, 0, 0
    XLib.XSync mDpy, 0
    Do While XLib.XCheckTypedWindowEvent(mDpy, mClip.Window, 28, VarPtr(e(0))) <> 0
        If e(5) = a Then TimeNow = e(6)
    Loop
End Function
