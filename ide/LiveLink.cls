VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LiveLink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The conversation with the process that has a project's controls (std-lib's Lives.bas; ide/DESIGN.md "Live controls"). Nothing here waits: what is
' asked goes out with the next Poll, and the answers come as events of a later one.
Option Explicit

Public Event Answered(ByVal A As PropertyBag, ByVal Look As StdPicture)
Public Event Gone(ByVal Code As Long)                                                ' the process has ended: with an error, or it was stopped

Private Const VIEW_SIZE As Long = 33554432
Private mName As String
Private mListener As LongPtr
Private mPipe As LongPtr            ' what is asked goes here,
Private mBack As LongPtr            ' and the answers come here
Private mProcess As LongPtr
Private mProcessId As Long
Private mView As LongPtr            ' memory for the pictures,
Private mBusyWith As Long
Private mViewName As String         ' and its name
Private mAsked As String            ' what is not sent yet
Private mWaits As Long              ' questions without an answer
Private mSince As Double            ' the last answer, or the first question after it

' Starts the program File, which was made with -live. "" or why not.
Public Function Begin(ByVal File As String, ByVal Folder As String) As String
    mName = PortName()
    mListener = PortListen(mName)
    If mListener = 0 Then Begin = "no connection can be made": Exit Function
    mView = PortMemory(VIEW_SIZE, mViewName)
    mProcess = PortStart(File, mName & " " & mViewName & " " & IIf(mView = 0, 0, VIEW_SIZE), Folder, "", mProcessId)
    If mProcess = 0 Then Finish: Begin = File & " cannot be started"
    mSince = Timer
End Function

Public Property Get Runs() As Boolean
    Runs = (mProcess <> 0)
End Property

' After the end: the number of the control whose turn it was, or 0.
Public Property Get BusyWith() As Long
    BusyWith = mBusyWith
End Property

Public Property Get ProcessId() As Long
    ProcessId = mProcessId
End Property

' For how many seconds it has owed an answer.
Public Property Get Silent() As Double
    If mWaits = 0 Or mProcess = 0 Then Exit Property
    Silent = Timer - mSince
    If Silent < 0 Then Silent = Silent + 86400                     ' (midnight)
End Property

Public Sub Ask(ByVal Q As PropertyBag, Optional ByVal IsAnswered As Boolean = True)
    Dim b() As Byte, s As String, n As Long
    If mProcess = 0 Then Exit Sub
    b = Q.Contents
    s = b
    n = LenB(s)
    mAsked = mAsked & ChrW$(CInt("&H" & Right$("000" & Hex$(n And 65535), 4))) & ChrW$(n \ 65536) & s
    If IsAnswered Then
        If mWaits = 0 Then mSince = Timer
        mWaits = mWaits + 1
    End If
End Sub

' Sends what was asked, and takes the answers that are there, for not much longer than Milliseconds.
Public Sub Poll(ByVal Milliseconds As Long)
    Dim s As String, t As Double, code As Long, gone As Boolean
    If mProcess = 0 Then Exit Sub
    If mPipe = 0 Then mPipe = PortAccept(mListener, mName)
    If mPipe <> 0 And mBack = 0 Then mBack = PortAccept(mListener, mName)
    If mBack <> 0 Then
        If mAsked <> "" Then
            s = mAsked: mAsked = ""
            gone = Not PortSend(mPipe, s)          ' (its last words may be there)
        End If
        t = Timer
        Do While PortWaiting(mBack) > 0
            If Not PortReceive(mBack, s) Then Lost: Exit Sub
            TakeAnswers s
            If mProcess = 0 Then Exit Sub                          ' (an answer made the IDE stop it)
            If Abs(Timer - t) * 1000 >= Milliseconds Then Exit Do
        Loop
        If gone Then Lost: Exit Sub
        If mBack = 0 Then Exit Sub
        If PortWaiting(mBack) >= 0 Then Exit Sub
    End If
    If PortEnded(mProcess, code) Then mProcess = 0: Lost code
End Sub

' (the conversation has ended: the process follows)
Private Sub Lost(Optional ByVal Code As Long = -1)
    Dim k As Long
    If Code = -1 And mProcess <> 0 Then
        For k = 1 To 100
            If PortEnded(mProcess, Code) Then mProcess = 0: Exit For
            PortSleep 2
        Next
    End If
    Finish
    RaiseEvent Gone(Code)
End Sub

Private Sub TakeAnswers(ByVal Text As String)
    Dim at As Long, n As Long, b() As Byte, a As PropertyBag, look As StdPicture, what As String, q As PropertyBag
    at = 1
    Do While at < Len(Text) And mProcess <> 0
        n = (AscW(Mid$(Text, at, 1)) And 65535) + (AscW(Mid$(Text, at + 1, 1)) And 65535) * 65536
        b = Mid$(Text, at + 2, n \ 2)
        at = at + 2 + n \ 2
        Set a = New PropertyBag
        a.Contents = b
        what = a.ReadProperty("do")
        If what = "half" Then
            Set q = New PropertyBag
            q.WriteProperty "do", "seen"
            q.WriteProperty "half", a.ReadProperty("half")
            Ask q, False
        Else
            Set look = Nothing
            If a.ReadProperty("bytes", 0) > 0 Then
                Set look = PictureAt(mView + a.ReadProperty("at"), a.ReadProperty("bytes"), a.ReadProperty("lookw"))
            ElseIf Not IsEmpty(a.ReadProperty("look", Empty)) Then
                b = a.ReadProperty("look")
                Set look = PictureAt(VarPtr(b(0)), UBound(b) + 1, a.ReadProperty("lookw"))
            End If
            mWaits = mWaits - a.ReadProperty("skipped", 0) - IIf(what = "look", 0, 1)
            If mWaits < 0 Then mWaits = 0
            mSince = Timer
            RaiseEvent Answered(a, look)
        End If
    Loop
End Sub

Private Function PictureAt(ByVal Address As LongPtr, ByVal Bytes As Long, ByVal Wide As Long) As StdPicture
    Set PictureAt = [@LivePicture](Address, Wide, Bytes \ 4 \ Wide)
End Function

' Ends the process, whatever it does.
Public Sub Finish()
    Dim k As Long, code As Long
    If mProcess <> 0 Then
        PortKill mProcess
        For k = 1 To 50
            If PortEnded(mProcess, code) Then Exit For
            PortSleep 1
        Next
        PortClose mProcess
    End If
    mProcess = 0
    PortClose mPipe: PortClose mBack: PortClose mListener
    mBusyWith = 0
    If mView <> 0 Then mBusyWith = PortNumber(mView + VIEW_SIZE - 16)
    If mViewName <> "" Then PortForget mView, VIEW_SIZE, mViewName
    PortDone mName
    mView = 0: mViewName = "": mName = ""
    mPipe = 0: mBack = 0: mListener = 0: mWaits = 0: mAsked = ""
End Sub

Private Sub Class_Terminate()
    Finish
End Sub
