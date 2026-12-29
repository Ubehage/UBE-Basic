VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Download"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A transfer of AsyncRead: what its thread (SysWeb.SysFetch) and the UserControl's share. Downloads.bas starts it and tells the UserControl.
Option Explicit

Public Kind As Long               ' AsyncTypeConstants
Public Name As String
Public Target As String
Public Options As Long            ' AsyncReadConstants

Private mGate As LongLong         ' guards what follows
Private mWindow As LongLong       ' gets a message when there is something to tell; 0: Teller hears it at once
Private mTeller As UserControl
Private mStopped As Boolean
Private mGrip As LongLong         ' what the transfer waits at: SysFetchStop ends that
Private mNotes() As DownloadNote  ' not told yet: from mFirst on, mCount of them
Private mFirst As Long
Private mCount As Long
Private mIsDone As Boolean
Private mNow As DownloadNote      ' how it stands

Private mAt As LongLong           ' what was read (its thread's alone until it is done)
Private mRoom As LongLong
Private mFile As LongLong         ' or the file where it is
Private mPath As String
Private mNumber As Long           ' the error that ended it
Private mText As String

Friend Sub Start(ByVal Window As LongLong, ByVal Teller As UserControl)
    mWindow = Window
    Set mTeller = Teller
End Sub

Private Sub Class_Terminate()
    If mFile <> 0 Then SysFileClose mFile: SysFileDelete mPath        ' (it never became whole)
    If mAt <> 0 Then MemFree mAt
End Sub

' ---------------------------------------------------------------- for the transfer

' The step it is at. BytesDownloaded notes that nobody has seen yet become one.
Friend Sub Tell(ByVal Code As Long, ByVal Text As String)
    Dim k As Long, first As Boolean
    SysLockEnter mGate
    mNow.Code = Code
    mNow.Text = Text
    If Not mStopped Then
        If mCount > 0 And Code = vbAsyncStatusCodeDownloadingData Then
            k = mFirst + mCount - 1
            If mNotes(k).Code = Code Then mNotes(k) = mNow: SysLockLeave mGate: Exit Sub
        End If
        first = Append(mNow)
    End If
    SysLockLeave mGate
    If first Then Knock
End Sub

Private Function Append(Note As DownloadNote) As Boolean
    Append = (mCount = 0)
    If Append Then mFirst = 0
    If mFirst + mCount = 0 Then
        ReDim mNotes(0 To 7)
    ElseIf mFirst + mCount > UBound(mNotes) Then
        ReDim Preserve mNotes(0 To mFirst + mCount + 8)
    End If
    mNotes(mFirst + mCount) = Note
    mCount = mCount + 1
End Function

Private Sub Knock()
    If mWindow <> 0 Then
        Win32.PostMessageW mWindow, 32771, 0, 0                       ' WM_APP + 3: UserControl.OnMessage
    ElseIf Not mTeller Is Nothing Then
        TellNotes mTeller, Me
    End If
End Sub

Friend Property Let Size(ByVal Bytes As LongLong)
    SysLockEnter mGate
    mNow.Size = Bytes
    SysLockLeave mGate
End Property

Friend Property Get Got() As LongLong
    Got = mNow.Got
End Property

Friend Property Get Size() As LongLong
    Size = mNow.Size
End Property

' Some bytes came. False: no more are wanted.
Friend Function Took(ByVal Address As LongLong, ByVal Bytes As LongLong) As Boolean
    Dim n As LongLong, e As Long
    If mStopped Then Exit Function
    If Kind = vbAsyncTypeFile Then
        If mFile = 0 Then OpenFile
        If mFile = 0 Then Exit Function
        e = SysFileWrite(mFile, mNow.Got, Address, Bytes, n)
        If e <> 0 Then Fail IIf(e = 112, 61, 57), "": Exit Function
    Else
        If mNow.Got + Bytes > mRoom Then
            n = mRoom * 2
            If n < mNow.Size Then n = mNow.Size
            If n < mNow.Got + Bytes Then n = mNow.Got + Bytes
            Grow n
        End If
        MemCopy mAt + mNow.Got, Address, Bytes
    End If
    SysLockEnter mGate
    mNow.Got = mNow.Got + Bytes
    SysLockLeave mGate
    Took = True
End Function

Private Sub Grow(ByVal Room As LongLong)
    Dim p As LongLong
    p = MemAlloc(Room)
    If mAt <> 0 Then MemCopy p, mAt, mNow.Got: MemFree mAt
    mAt = p
    mRoom = Room
End Sub

Private Sub OpenFile()
    Dim device As Boolean
    mPath = SysTempFile()
    If mPath <> "" Then If SysFileOpen(mPath, 2, 0, True, mFile, device) <> 0 Then mFile = 0
    If mFile = 0 Then Fail 735, ""
End Sub

' It ends with an error (Text "": the text of the number). The first one counts.
Friend Sub Fail(ByVal Number As Long, ByVal Text As String)
    If mNumber <> 0 Then Exit Sub
    mNumber = Number
    mText = Text
    If mText = "" Then mText = Error$(Number)
End Sub

Friend Property Get HasFailed() As Boolean
    HasFailed = (mNumber <> 0)
End Property

' What SysFetchStop can end, 0 for nothing any more. False: it is to stop already.
Friend Function Hold(ByVal Grip As LongLong) As Boolean
    SysLockEnter mGate
    Hold = Not mStopped
    mGrip = Grip
    SysLockLeave mGate
End Function

Friend Property Get IsStopped() As Boolean
    SysLockEnter mGate
    IsStopped = mStopped
    SysLockLeave mGate
End Property

' Its thread is ready with it.
Friend Sub Finish()
    Dim first As Boolean
    If mNumber = 0 And Kind = vbAsyncTypeFile And mFile = 0 Then OpenFile        ' (an empty file is a file too)
    If mFile <> 0 And mNumber = 0 Then SysFileClose mFile: mFile = 0
    If mNumber <> 0 Then Tell vbAsyncStatusCodeError, mText Else If mNow.Code <> vbAsyncStatusCodeEndDownloadData Then _
        Tell vbAsyncStatusCodeEndDownloadData, Target
    SysLockEnter mGate
    mIsDone = True
    first = (mCount = 0)
    SysLockLeave mGate
    If first Then Knock
End Sub

' ---------------------------------------------------------------- for the UserControl

' The next note that was not told yet.
Friend Function NextNote(Note As DownloadNote) As Boolean
    SysLockEnter mGate
    If mCount > 0 And Not mStopped Then
        Note = mNotes(mFirst)
        mFirst = mFirst + 1
        mCount = mCount - 1
        NextNote = True
    End If
    SysLockLeave mGate
End Function

' Everything is told and it has ended. Note: how it ended. (Once only.)
Friend Function IsOver(Note As DownloadNote) As Boolean
    SysLockEnter mGate
    If mIsDone And mCount = 0 And Not mStopped Then
        Note = mNow
        mIsDone = False
        IsOver = True
    End If
    SysLockLeave mGate
End Function

Friend Sub Halt()
    Dim grip As LongLong
    SysLockEnter mGate
    mStopped = True
    grip = mGrip
    mGrip = 0
    If grip <> 0 Then SysFetchStop grip, True
    SysLockLeave mGate
    If grip <> 0 Then SysFetchStop grip, False
    Set mTeller = Nothing
End Sub

Private Sub Check()
    If mNumber <> 0 Then Err.Raise mNumber, , mText
End Sub

' The bytes, or the name of the file.
Friend Function Content() As Variant
    Dim b() As Byte
    Check
    If Kind = vbAsyncTypeFile Then Content = mPath: Exit Function
    If mNow.Got = 0 Then
        b = ""
        Content = b
    Else
        ReDim b(0 To mNow.Got - 1)
        MemCopy VarPtr(b(0)), mAt, mNow.Got
        Content = b
    End If
End Function

Friend Function Picture() As StdPicture
    Check
    If mNow.Got = 0 Then RaiseNumber 481
    Set Picture = PictureOf(mAt, mNow.Got, 0, 0, 0)
End Function
