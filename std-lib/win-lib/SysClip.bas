Attribute VB_Name = "SysClip"
' The clipboard as Windows has it, for the class Clipboard. Values and formats: Transfers.bas.
Option Explicit

Private Declare Function OpenClipboard Lib "user32" (ByVal hWndNewOwner As LongPtr) As Long
Private Declare Function CloseClipboard Lib "user32" () As Long
Private Declare Function EmptyClipboard Lib "user32" () As Long
Private Declare Function SetClipboardData Lib "user32" (ByVal uFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare Function GetClipboardData Lib "user32" (ByVal uFormat As Long) As LongPtr
Private Declare Function IsClipboardFormatAvailable Lib "user32" (ByVal uFormat As Long) As Long
Private Declare Function EnumClipboardFormats Lib "user32" (ByVal uFormat As Long) As Long
Private Declare Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GetTickCount64 Lib "kernel32" () As LongLong
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function CreateEventW Lib "kernel32" (ByVal lpEventAttributes As LongPtr, ByVal bManualReset As Long, ByVal bInitialState As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function SetEvent Lib "kernel32" (ByVal hEvent As LongPtr) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal fWaitAll As Long, ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long) As Long
Private Declare Function PeekMessageW Lib "user32" (ByVal lpMsg As LongPtr, ByVal hWnd As LongPtr, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long

Private mWritten As Long                  ' Windows' number for the content after this program wrote it
' in a program whose threads may all use it (ProjectHomes):
Private mHas As Long                      ' the thread that has it open, or is about to; 0: none
Private mWaiting As Long                  ' how many wait for that
Private mFree As LongLong                 ' an event that wakes one of them
Private mWindow As LongLong               ' the window it was opened with

' Another program may have it open for a moment: that is waited for, up to a second.
Public Sub ClipOpen()
    Dim last As LongLong
    If ProjectHomes Then
        TakeTurn
        ' Windows tells those that open it from one another by the window only: without one, several can have it open at once, and the memory that one of them reads goes
        ' while it does
        mWindow = CreateWindowExW(0, StrPtr("STATIC"), 0, 0, 0, 0, 0, 0, -3, 0, 0, 0)          ' HWND_MESSAGE
        last = GetTickCount64() + 1000
        Do While OpenClipboard(mWindow) = 0
            If GetTickCount64() >= last Then GiveTurn: FormError 521
            WaitABit 0, 10
        Loop
    Else
        last = GetTickCount64() + 1000
        Do While OpenClipboard(0) = 0
            If GetTickCount64() >= last Then FormError 521
            Sleep 10
        Loop
    End If
End Sub

' One member of Clipboard is done as a whole before another thread of the program does one. The thread that has the turn runs no code of the program; but to get
' what was only promised Windows may send a message to a window of a thread that waits here (an OLE object's, which put itself there), so those look at such messages.
Private Sub TakeTurn()
    Dim was As Long, e As LongLong, k As Long
    was = AtomicCompareExchange(mHas, SysThreadId(), 0)
    If was = 0 Then Exit Sub
    ' (it is in the middle of one: a message that Windows sent meanwhile ran the code that is here now)
    If was = SysThreadId() Then FormError 521
    k = AtomicAdd(mWaiting, 1)
    If AtomicAdd(mFree, 0^) = 0 Then
        e = CreateEventW(0, 0, 0, 0)
        If AtomicCompareExchange(mFree, e, 0^) <> 0 Then k = CloseHandle(e)
    End If
    Do While AtomicCompareExchange(mHas, SysThreadId(), 0) <> 0
        WaitABit 1, 1000
    Loop
    k = AtomicAdd(mWaiting, -1)
End Sub

Private Sub GiveTurn()
    Dim k As Long
    If mWindow <> 0 Then k = DestroyWindow(mWindow): mWindow = 0
    k = AtomicExchange(mHas, 0)
    If AtomicAdd(mWaiting, 0) > 0 Then k = SetEvent(mFree)
End Sub

' Until the turn is free (Count 1) or for so long; messages that are sent to this thread come in.
Private Sub WaitABit(ByVal Count As Long, ByVal Milliseconds As Long)
    Dim k As Long, m(0 To 5) As LongLong
    k = MsgWaitForMultipleObjects(Count, VarPtr(mFree), 0, Milliseconds, 64)          ' QS_SENDMESSAGE
    k = PeekMessageW(VarPtr(m(0)), 0, 0, 0, &H400000)                                 ' PM_NOREMOVE, those only
End Sub

' Empties it, while it is open.
Public Sub ClipEmpty()
    EmptyClipboard
End Sub

' After the program changed it. Closing makes Windows add the forms it has of itself, which counts as another content.
Public Sub ClipClose()
    CloseClipboard
    If ProjectHomes Then
        If mWindow <> 0 Then DestroyWindow mWindow: mWindow = 0
        mWritten = GetClipboardSequenceNumber()
        GiveTurn
    Else
        mWritten = GetClipboardSequenceNumber()
    End If
End Sub

' After reading.
Private Sub ClipLeave()
    CloseClipboard
    If ProjectHomes Then GiveTurn
End Sub

' Puts Value (a String or a picture) there; what another program wrote goes away.
Public Sub ClipSet(ByVal Value As Variant, ByVal Code As Long)
    Dim v(0 To 5) As Variant, k As Long, i As Long, number As Long, text As String
    ClipOpen
    On Error GoTo Failed
    If GetClipboardSequenceNumber() <> mWritten Then
        EmptyClipboard
    ElseIf IsClipboardFormatAvailable(Code) <> 0 Then
        ' Windows keeps the forms it made from the old value: everything is written again, in the order it stands in
        For i = 0 To 5
            Do
                k = EnumClipboardFormats(k)
            Loop Until k = 0 Or k = 13 Or k = 8 Or k = 3 Or k = 14 Or (k >= 49152 And IsTextFormat(k))
            If k = 0 Then Exit For
            Select Case k
            Case Code, 17 - Code                      ' (the two kinds of metafile, 3 and 14, stand for one another)
            Case 13: v(i) = Array(k, TextOf(GetClipboardData(k)))
            Case 8: v(i) = Array(k, BitmapThere())
            Case Else: v(i) = Array(k, ValueOf(GetClipboardData(k), k))
            End Select
        Next
        EmptyClipboard
        For i = 0 To 5
            If IsArray(v(i)) Then Give v(i)(1), v(i)(0)
        Next
    End If
    Give Value, Code
    ClipClose
    Exit Sub
Failed:
    number = Err.Number: text = Err.Description
    ClipClose
    Err.Raise number, , text
End Sub

Private Sub Give(ByVal Value As Variant, ByVal Code As Long)
    Dim h As LongLong
    If Code = 8 Then
        ' first of all with its opacity, when it has any: some programs take the first format that they know
        h = HandleOf(Value, PngCode())
        If h <> 0 Then If SetClipboardData(PngCode(), h) = 0 Then GlobalFree h
    End If
    h = HandleOf(Value, Code)
    If h = 0 Then RaiseNumber 7
    If SetClipboardData(Code, h) <> 0 Then Exit Sub
    If Code <> 3 And Code <> 14 Then GlobalFree h             ' (a metafile that Windows did not take goes with the program)
    RaiseNumber 7
End Sub

Public Function ClipHas(ByVal Code As Long) As Boolean
    ClipHas = IsClipboardFormatAvailable(Code) <> 0
    If Not ClipHas And (Code = 2 Or Code = 8) Then ClipHas = IsClipboardFormatAvailable(PngCode()) <> 0
End Function

Public Function ClipText(ByVal Code As Long) As String
    Dim h As LongLong
    ClipOpen
    On Error GoTo Failed
    If Code = 1 Then
        h = GetClipboardData(13)
        If h <> 0 Then ClipText = TextOf(h)
    Else
        h = GetClipboardData(Code)
        If h <> 0 Then ClipText = ValueOf(h, Code)
    End If
    ClipLeave
    Exit Function
Failed:
    ClipLeave
    Err.Raise Err.Number, , Err.Description
End Function

' The bitmap, while the clipboard is open: with its opacity when that is there. Nothing when there is none.
Private Function BitmapThere() As StdPicture
    Dim h As LongLong
    h = GetClipboardData(PngCode())
    If h <> 0 Then
        On Error Resume Next                           ' (a PNG file that is no good: the plain one)
        Set BitmapThere = ValueOf(h, PngCode())
        ErrClear
        On Error GoTo 0
        If Not BitmapThere Is Nothing Then Exit Function
    End If
    h = GetClipboardData(8)                            ' Windows makes CF_BITMAP and CF_DIB from one another
    If h <> 0 Then Set BitmapThere = ValueOf(h, 8)
End Function

' A picture; Code 0 is the first format there is one in. Nothing when there is none.
Public Function ClipPicture(ByVal Code As Long) As StdPicture
    Dim h As LongLong, k As Long
    ClipOpen
    On Error GoTo Failed
    k = Code
    If k = 0 Then
        Do
            k = EnumClipboardFormats(k)
        Loop Until k = 0 Or IsPictureFormat(k)
    End If
    If k = 0 Or k = 2 Or k = 8 Then
        Set ClipPicture = BitmapThere()
    Else
        h = GetClipboardData(k)
        If h <> 0 Then Set ClipPicture = ValueOf(h, k)
    End If
    ClipLeave
    Exit Function
Failed:
    ClipLeave
    Err.Raise Err.Number, , Err.Description
End Function
