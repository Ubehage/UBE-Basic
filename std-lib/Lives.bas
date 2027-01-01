Attribute VB_Name = "Lives"
' The controls that the IDE's designer shows (compiler/DESIGN.md "Live controls"). A project that is compiled with -live starts in LiveMain: it
' connects to the IDE, makes the controls that the IDE asks for, and sends their pictures, values and what they write of themselves.
' A question or an answer is the contents of a PropertyBag: the control's number "id", what to do ("do"), and what belongs to that. A message is
' any number of them, each after its length. Pictures go through memory that both see.
Option Explicit

Private Const MOST As Long = 24              ' answers in one message
Private Const HOST_SIZE As Long = 2048       ' how wide and high the form is that all stand on
Private mPipe As LongLong           ' what the IDE says comes here,
Private mBack As LongLong           ' and the answers go here (a pipe of Windows does one thing at a time)
Private mWaiting As Collection      ' what the IDE said and is not done yet: PropertyBags
Private mNewest() As Long           ' for each control how many sizes were asked for; a question has its number in IsFor
Private mLock As Mutex
#If GtkControls Then
Private mSpots() As Spot            ' by their numbers
#Else
Private mSpots() As LiveSpot        ' by their numbers
#End If
Private mLast As Long
Private mHost As LiveSpot           ' the form that they all stand on
Private mLooked As Double           ' when the pictures were last looked at
Private mView As LongLong           ' the memory for pictures: two halves,
Private mHalf As LongLong           ' of this size;
Private mNow As Long                ' the one that is being filled,
Private mUsed As LongLong           ' so far;
Private mTaken(0 To 1) As Boolean   ' the IDE has not looked at all of it yet
Private mOut As String              ' answers that are not sent yet
Private mOutCount As Long
#If GtkControls Then
Private mOwed(0 To 23) As Spot      ' made or sized, but not answered yet,
#Else
Private mOwed(0 To 23) As LiveSpot  ' made or sized, but not answered yet,
#End If
Private mOwedFor(0 To 23) As String ' for this;
Private mOwedCount As Long          ' as long as there are any, the form that they stand on is not drawn (WM_SETREDRAW), which is much quicker
Private mFreeX As Long              ' where the next control goes on that form: in rows
Private mFreeY As Long
Private mRowHigh As Long
Private mIsQuiet As Boolean
#If GtkControls Then
Private mPaged As Spot              ' whose property pages are open
#Else
Private mPaged As LiveSpot          ' whose property pages are open
#End If
Private mSkipped As Long            ' questions that get no answer of their own
Private mSheetDc As LongLong        ' the bitmap that windows are drawn on,
Private mSheet As LongLong
Private mSheetBits As LongLong
Private mSheetW As Long             ' and its size
Private mSheetH As Long

' The start of the program: Command has the name of the IDE's pipe, that of the memory and its size. What the IDE asks is done one after the other,
' until it has gone.
Public Sub LiveMain()
    Dim t As Thread, q As PropertyBag, w() As String
    w = Split(Trim$(Command$), " ")
    If UBound(w) < 2 Then Exit Sub
    mPipe = SysDebugOpen(w(0))
    mBack = SysDebugOpen(w(0))
    If mPipe = 0 Or mBack = 0 Then Exit Sub
    mView = SysDebugMap(w(1), CLngLng(w(2)))
    If mView <> 0 Then mHalf = CLngLng(w(2)) \ 2
    ' (the IDE started this program in the project's folder; a control may change the current one)
    LiveFolder = CurDir$()
    If Right$(LiveFolder, 1) <> SysPathMark() Then LiveFolder = LiveFolder & SysPathMark()
    GuiStart
    ReDim mSpots(0 To 63): ReDim mNewest(0 To 63)
    Set mWaiting = New Collection
    LiveLast = AddressOf LastWords
    Set mHost = New LiveSpot
    mHost.StartHost
    Set mLock = New Mutex
    Set t = CallNew LiveListen(MainWindow)
    t.LetGo
    Do
        Do
            Set q = TakeNext()
            If q Is Nothing Then Exit Do
            LiveDo q
            Busy 0
        Loop
        PayOwed
        Pump
    Loop
End Sub

' An error of a control that nobody handled ends the program; the IDE is told which one. Text: a StrPtr.
Public Function LastWords(ByVal Block As LongLong, ByVal Text As LongLong) As Long
    Dim a As PropertyBag
    LiveLast = 0                ' (one of these lines may fail too)
    On Error Resume Next
    Set a = New PropertyBag
    a.WriteProperty "do", "last"
    a.WriteProperty "text", StrTake(StrCopy(Text))
    Send a
    Flush
End Function

' Apply in the dialog of property pages: the form in the IDE shows it at once.
Public Function PagesApplied(ByVal Block As LongLong, ByVal Text As LongLong) As Long
    Answer mPaged, "look", False
    Flush
End Function

' The thread that reads, so that the IDE never waits to say something.
Public Sub LiveListen(ByVal Wake As LongLong)
    Dim s As String, b() As Byte, q As PropertyBag, at As Long, n As Long, k As Long
    Do While SysDebugReceive(mPipe, s)
        at = 1
        Do While at < Len(s)
            n = MemLong(StrPtr(s) + 2 * (at - 1))
            b = Mid$(s, at + 2, n \ 2)
            at = at + 2 + n \ 2
            Set q = New PropertyBag
            q.Contents = b
            If q.ReadProperty("do") = "seen" Then
                mTaken(q.ReadProperty("half")) = False
            Else
                mLock.Enter
                If q.ReadProperty("do") = "size" Then
                    k = q.ReadProperty("id")
                    If k > UBound(mNewest) Then ReDim Preserve mNewest(0 To 2 * k)
                    mNewest(k) = mNewest(k) + 1
                    q.IsFor = CStr(mNewest(k))
                End If
                mWaiting.Put q
                mLock.Leave
            End If
        Loop
        Win32.PostMessageW Wake, 0, 0, 0
    Loop
    SysExit 0                                      ' (also when a control never comes back)
End Sub

' The next question. A size that a newer one follows already is left out.
Private Function TakeNext() As PropertyBag
    Dim q As PropertyBag
    mLock.Enter
    Do While mWaiting.Count > 0
        Set q = mWaiting.At(1)
        mWaiting.TakeOut 1
        If q.IsFor = "" Then Exit Do
        If q.IsFor = CStr(mNewest(q.ReadProperty("id"))) Then Exit Do
        Set q = Nothing
        mSkipped = mSkipped + 1
    Loop
    mLock.Leave
    Set TakeNext = q
End Function

' The next message, or a wait for one. A control that paints itself without being asked (a Timer) is sent again, at most ten times in a second.
Private Sub Pump()
    Dim msg(0 To 5) As LongLong, some As Boolean, h As LongLong, i As Long
    Flush
    If Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) <> 0 Then
        If MemLong(VarPtr(msg(1))) = 15 Then                              ' WM_PAINT
            h = msg(0)
            Do While h <> 0
                If Win32.GetParent(h) = mHost.Handle Then Exit Do
                h = Win32.GetParent(h)
            Loop
            For i = 1 To mLast
                If h <> 0 Then If Not mSpots(i) Is Nothing Then If mSpots(i).Handle = h Then mSpots(i).IsOld = True: Exit For
            Next
        End If
        MessageTaken 0, VarPtr(msg(0))
        Exit Sub
    End If
    For i = 1 To mLast
        If Not mSpots(i) Is Nothing Then If mSpots(i).IsOld Then some = True: Exit For
    Next
    If Not some Then Win32.WaitMessage: Exit Sub
    If Abs(Timer - mLooked) < 0.1 Then SysDebugWait: Exit Sub
    For i = 1 To mLast
        If Not mSpots(i) Is Nothing Then If mSpots(i).IsOld Then Busy i: Answer mSpots(i), "look", False
    Next
    Busy 0
    mLooked = Timer
End Sub

' The answer for S comes together with others.
#If GtkControls Then
Private Sub Owe(ByVal S As Spot, ByVal What As String)
#Else
Private Sub Owe(ByVal S As LiveSpot, ByVal What As String)
#End If
    Set mOwed(mOwedCount) = S
    mOwedFor(mOwedCount) = What
    mOwedCount = mOwedCount + 1
    If mOwedCount = MOST Then PayOwed
End Sub

Private Sub PayOwed()
    Dim i As Long
    Quiet False
    For i = 0 To mOwedCount - 1
        Busy mOwed(i).Id
        Answer mOwed(i), mOwedFor(i), (mOwedFor(i) = "new")
        Set mOwed(i) = Nothing
    Next
    mOwedCount = 0
    Busy 0
End Sub

' The control whose turn it is, for the IDE to know when it ends the program or does not come back: the last 16 bytes of the memory.
Private Sub Busy(ByVal Id As Long)
    If mView <> 0 Then MemLong(mView + 2 * mHalf - 16) = Id
End Sub

Private Sub Quiet(ByVal IsQuiet As Boolean)
    If IsQuiet = mIsQuiet Then Exit Sub
    mIsQuiet = IsQuiet
    Win32.SendMessageW mHost.Handle, 11, IIf(IsQuiet, 0, 1), 0                 ' WM_SETREDRAW
End Sub

Public Function HostSize() As Long
    HostSize = HOST_SIZE
End Function

' A place on the form that all stand on, where nothing else is as long as there is room: covered windows take Windows long.
Public Sub SpotPlace(ByVal Wide As Long, ByVal High As Long, ByRef X As Long, ByRef Y As Long)
    If mFreeX > 0 And mFreeX + Wide > HOST_SIZE Then mFreeX = 0: mFreeY = mFreeY + mRowHigh: mRowHigh = 0
    If mFreeY > 0 And mFreeY + High > HOST_SIZE Then mFreeX = 0: mFreeY = 0: mRowHigh = 0
    X = mFreeX: Y = mFreeY
    mFreeX = mFreeX + Wide
    If High > mRowHigh Then mRowHigh = High
End Sub

Private Sub Drop(ByVal Id As Long)
#If GtkControls Then
    Dim s As Spot
#Else
    Dim s As LiveSpot
#End If
    If Id < 1 Or Id > mLast Then Exit Sub
    Set s = mSpots(Id)
    Set mSpots(Id) = Nothing
    If s Is Nothing Then Exit Sub
    On Error Resume Next
    s.TearDown
End Sub

Private Sub LiveDo(ByVal Q As PropertyBag)
#If GtkControls Then
    Dim what As String, s As Spot, id As Long, v As Variant
#Else
    Dim what As String, s As LiveSpot, id As Long, v As Variant
#End If
    On Error GoTo Failed
    what = Q.ReadProperty("do")
    id = Q.ReadProperty("id", 0)
    If what = "new" Or what = "size" Then Quiet True Else PayOwed
    Busy id
    Select Case what
    Case "drop": Drop id: Exit Sub
    Case "around"
        If id > 0 And id <= mLast Then If Not mSpots(id) Is Nothing Then mSpots(id).TakeAround Q
        Exit Sub
    Case "new"
        Drop id
        If id > UBound(mSpots) Then ReDim Preserve mSpots(0 To 2 * id)
        If id > mLast Then mLast = id
#If GtkControls Then
        If LCase$(Left$(Q.ReadProperty("class", ""), 6)) = "vb.gtk" Then Set s = New GtkSpot Else Set s = New FormSpot
#Else
        Set s = New LiveSpot
#End If
        Set mSpots(id) = s
        s.Start mHost.Handle, id, Q
        Owe s, what
        Exit Sub
    End Select
    If id > 0 And id <= mLast Then Set s = mSpots(id)
    If s Is Nothing Then Exit Sub
    Select Case what
    Case "size"
        s.Resized Q.ReadProperty("w"), Q.ReadProperty("h")
        Owe s, what
    Case "view"
        s.IsSeen = Q.ReadProperty("seen")
        If s.IsOld Then Answer s, "look", False
    Case "watch"
        s.Watched = Q.ReadProperty("watched")
        Answer s, what, True
    Case "name"
        s.Renamed Q.ReadProperty("name"), Q.ReadProperty("index", -1)
        Answer s, what, True
    Case "set"
#If GtkControls Then
        If Q.Raw("value", v) Then s.Put Q.ReadProperty("name"), v
#Else
        If Q.Raw("value", v) Then CallByName s.Box, Q.ReadProperty("name"), IIf(IsObject(v), VbSet, VbLet), v
#End If
        Answer s, what, True
    Case "pages"
        PagesPlace(0) = Q.ReadProperty("x1"): PagesPlace(1) = Q.ReadProperty("y1"): PagesPlace(2) = Q.ReadProperty("x2"): PagesPlace(3) = Q.ReadProperty("y2")
        Flush
        Set mPaged = s
        LiveApplied = AddressOf PagesApplied
        [@DarkPages] Q.ReadProperty("dark", "")
        If PagesDress <> 0 Then Styles.DarkProcess True
#If GtkControls Then
        s.OpenPages Q.ReadProperty("owner", 0)
#Else
        s.Box.PagesOver Q.ReadProperty("owner", 0)
#End If
        If PagesDress <> 0 Then Styles.DarkProcess False
        LiveApplied = 0
        Set mPaged = Nothing
        Answer s, what, True
    End Select
    Exit Sub
Failed:
    Dim a As PropertyBag
    Set a = New PropertyBag
    a.WriteProperty "do", what
    a.WriteProperty "id", id
    a.WriteProperty "error", Err.Number
    a.WriteProperty "text", Err.Description
    If what = "new" Then Drop id
    If what = "pages" And PagesDress <> 0 Then Styles.DarkProcess False
    Send a
End Sub

' How a window looks: Wide by High pixels, 32 bits each, the lowest row first. False: it cannot be seen.
Public Function WindowPixels(ByVal Window As LongLong, ByVal Wide As Long, ByVal High As Long, b() As Byte) As Boolean
    Dim h(0 To 9) As Long, dc As LongLong, y As Long, line As LongLong
    If Window = 0 Or Wide <= 0 Or High <= 0 Then Exit Function
    If Wide > mSheetW Or High > mSheetH Then
        If mSheetDc = 0 Then mSheetDc = Win32.CreateCompatibleDC(0)
        If Wide > mSheetW Then mSheetW = (Wide + 511) And Not 255
        If High > mSheetH Then mSheetH = (High + 511) And Not 255
        h(0) = 40: h(1) = mSheetW: h(2) = mSheetH: h(3) = &H200001             ' BITMAPINFOHEADER: a plane, 32 bits
        dc = Win32.CreateDIBSection(mSheetDc, VarPtr(h(0)), 0, VarPtr(mSheetBits), 0, 0)
        If dc = 0 Then mSheetW = 0: mSheetH = 0: RaiseNumber 7
        Win32.SelectObject mSheetDc, dc
        If mSheet <> 0 Then Win32.DeleteObject mSheet
        mSheet = dc
    End If
    If Win32.PrintWindow(Window, mSheetDc, 0) = 0 Then Exit Function
    Win32.GdiFlush
    line = Wide * 4^
    ReDim b(0 To line * High - 1)
    For y = 0 To High - 1
        MemCopy VarPtr(b(0)) + y * line, mSheetBits + (mSheetH - High + y) * CLngLng(mSheetW) * 4, line
    Next
    WindowPixels = True
End Function

Private Sub Send(ByVal A As PropertyBag)
    Dim b() As Byte, s As String, n As Long
    If mSkipped > 0 Then A.WriteProperty "skipped", mSkipped: mSkipped = 0
    b = A.Contents
    s = b
    n = LenB(s)
    mOut = mOut & Space$(2) & s
    MemLong(StrPtr(mOut) + LenB(mOut) - n - 4) = n
    mOutCount = mOutCount + 1
    If mOutCount >= MOST Then Flush
End Sub

' Sends what is ready. The half of the memory that its pictures are in belongs to the IDE until that says "seen".
Private Sub Flush()
    Dim a As PropertyBag, ok As Boolean
    If mOutCount = 0 Then Exit Sub
    If mUsed > 0 Then
        mTaken(mNow) = True
        Set a = New PropertyBag
        a.WriteProperty "do", "half"
        a.WriteProperty "half", mNow
        mOutCount = 0
        mUsed = 0
        Send a
        mNow = 1 - mNow
    End If
    ok = SysDebugSend(mBack, mOut)
    mOut = ""
    mOutCount = 0
End Sub

' The place in the memory for N bytes of a picture; -1: there is none, it goes with the message.
Private Function RoomFor(ByVal N As LongLong) As LongLong
    RoomFor = -1
    If N > mHalf - 16 Or mView = 0 Then Exit Function
    If mUsed + N > mHalf - 16 Then Flush
    If mUsed = 0 And mTaken(mNow) Then
        Flush
        If mTaken(mNow) Then Exit Function
    End If
    RoomFor = mNow * mHalf + mUsed
    mUsed = (mUsed + N + 15) And Not 15^
End Function

' The control's picture, if it is another one, and its size when it chose that; with Values also its values and what it writes of itself.
#If GtkControls Then
Private Sub Answer(ByVal S As Spot, ByVal What As String, ByVal Values As Boolean)
#Else
Private Sub Answer(ByVal S As LiveSpot, ByVal What As String, ByVal Values As Boolean)
#End If
    Dim a As PropertyBag, b() As Byte, n As Variant, v As Variant, own As LiveBag, isIt As Boolean, at As LongLong
    Set a = New PropertyBag
    a.WriteProperty "do", What
    a.WriteProperty "id", S.Id
    isIt = S.SizedItself()
    If isIt Or What = "new" Then a.WriteProperty "w", S.Wide: a.WriteProperty "h", S.High
#If GtkControls Then
    If S.IsClear Then a.WriteProperty "clear", True
    If What = "new" And S.Refused <> "" Then a.WriteProperty "refused", S.Refused
#Else
    If S.Box.SeesThrough Then a.WriteProperty "clear", True
#End If
    If S.IsSeen Then
        If S.NewLook(b) Then
            at = RoomFor(UBound(b) + 1)
            If at >= 0 Then
                MemCopy mView + at, VarPtr(b(0)), UBound(b) + 1
                a.WriteProperty "at", CLng(at)
                a.WriteProperty "bytes", UBound(b) + 1
                a.WriteProperty "lookw", S.Wide
            Else
                a.WriteProperty "look", b
                a.WriteProperty "lookw", S.Wide
            End If
        End If
    Else
        S.IsOld = True
    End If
    If What = "look" And Not a.Raw("bytes", v) And Not a.Raw("look", v) And Not isIt Then Exit Sub
    If Values Then
        On Error Resume Next
        For Each n In Split(S.Watched, "|")
            Err.Clear
            v = Empty
#If GtkControls Then
            GetValue S.Held, n, v
#Else
            GetValue S.Box, n, v
#End If
            If Err.Number = 0 Then a.WriteProperty "p:" & n, v
        Next
        On Error GoTo Failed
        Set own = New LiveBag
        own.Start a
#If GtkControls Then
        S.WriteOwn own
#Else
        S.Box.WriteInto own
#End If
        a.WriteProperty "names", own.Names
    End If
    Send a
    Exit Sub
Failed:
    a.WriteProperty "error", Err.Number
    a.WriteProperty "text", Err.Description
    Send a
End Sub

Private Sub GetValue(ByVal From As Object, ByVal Name As String, ByRef Value As Variant)
    Dim v As Variant
    v = Array(CallByName(From, Name, VbGet))
    If IsObject(v(0)) Then Set Value = v(0) Else Value = v(0)
End Sub
