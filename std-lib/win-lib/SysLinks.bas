Attribute VB_Name = "SysLinks"
' Windows' Dynamic Data Exchange (compiler/DESIGN.md "DDE"): messages between a window of the program that has a value and one of the program that
' shows it. Each side of a conversation has a hidden window of its own; DdeLink, DdeSource and DdeTalk are what stands behind them. A program that
' uses no link has none of this.
Option Explicit

Private Declare Function GlobalAddAtomW Lib "kernel32" (ByVal lpString As LongPtr) As Integer
Private Declare Function GlobalDeleteAtom Lib "kernel32" (ByVal nAtom As Long) As Integer
Private Declare Function GlobalGetAtomNameW Lib "kernel32" (ByVal nAtom As Long, ByVal lpBuffer As LongPtr, ByVal nSize As Long) As Long
Private Declare Function PackDDElParam Lib "user32" (ByVal msg As Long, ByVal uiLo As LongPtr, ByVal uiHi As LongPtr) As LongPtr
Private Declare Function UnpackDDElParam Lib "user32" (ByVal msg As Long, ByVal lParam As LongPtr, ByVal puiLo As LongPtr, ByVal puiHi As LongPtr) As Long
Private Declare Function FreeDDElParam Lib "user32" (ByVal msg As Long, ByVal lParam As LongPtr) As Long
Private Declare Function IsWindowUnicode Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, _
    ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, ByVal lpdwResult As LongPtr) As LongPtr
Private Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal bWaitAll As Long, _
    ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function GlobalSize Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal ho As LongPtr) As Long
Private Declare Function DeleteMetaFile Lib "gdi32" (ByVal hmf As LongPtr) As Long
Private Declare Function DeleteEnhMetaFile Lib "gdi32" (ByVal hmf As LongPtr) As Long

Private Const CLASS_NAME As String = "UbeLink"
Private Const DDE_INITIATE As Long = &H3E0
Private Const DDE_TERMINATE As Long = &H3E1
Private Const DDE_ADVISE As Long = &H3E2
Private Const DDE_UNADVISE As Long = &H3E3
Private Const DDE_ACK As Long = &H3E4
Private Const DDE_DATA As Long = &H3E5
Private Const DDE_REQUEST As Long = &H3E6
Private Const DDE_POKE As Long = &H3E7
Private Const DDE_EXECUTE As Long = &H3E8
' The flags of a block and of an answer.
Private Const F_YES As Long = 32768                ' an answer: done; a block: an answer is wanted
Private Const F_LATER As Long = 16384              ' an answer: busy; ADVISE: tell without the value
Private Const F_FREE As Long = 8192                ' whoever gets the block gives it back
Private Const F_ASKED As Long = 4096               ' the value answers a request

Private mKnown As Long                             ' the window class is there

Private PerThread mTops() As LongLong              ' the windows that a call goes to
Private PerThread mTopCount As Long
' While a program that has called gets its answer, changed values wait: a program made by VB6 loses the event of one that comes before the answer.
Private PerThread mHolds As Long
Private PerThread mHeld() As LongLong              ' the controls
Private PerThread mHeldCount As Long

' ---------------------------------------------------------------- windows

' A hidden window for the object at Owner: What 1 a DdeLink, 2 a DdeSource, 3 a DdeTalk.
Public Function EndWindow(ByVal What As Long, ByVal Owner As LongLong) As LongLong
    Dim wc(0 To 9) As LongLong
    If mKnown = 0 Then
        MemLong(VarPtr(wc(0))) = 80
        wc(1) = AddressOf EndProc
        wc(2) = 8 * 4294967296^                    ' cbWndExtra
        wc(3) = SysInstance()
        wc(8) = StrPtr(CLASS_NAME)
        Win32.RegisterClassExW VarPtr(wc(0))        ' (a second thread that comes here too changes nothing)
        mKnown = 1
    End If
    EndWindow = Win32.CreateWindowExW(0, StrPtr(CLASS_NAME), 0, &H80000000, 0, 0, 0, 0, 0, 0, SysInstance(), 0)
    If EndWindow = 0 Then RaiseNumber 7
    Win32.SetWindowLongPtrW EndWindow, 0, What
    Win32.SetWindowLongPtrW EndWindow, -21, Owner
End Function

Private Function LinkAt(ByVal Address As LongLong) As DdeLink
    Dim o As DdeLink
    MemLongLong(VarPtr(o)) = Address
    Set LinkAt = o
    MemLongLong(VarPtr(o)) = 0
End Function

Private Function SourceAt(ByVal Address As LongLong) As DdeSource
    Dim o As DdeSource
    MemLongLong(VarPtr(o)) = Address
    Set SourceAt = o
    MemLongLong(VarPtr(o)) = 0
End Function

Private Function TalkAt(ByVal Address As LongLong) As DdeTalk
    Dim o As DdeTalk
    MemLongLong(VarPtr(o)) = Address
    Set TalkAt = o
    MemLongLong(VarPtr(o)) = 0
End Function

Public Function EndProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim at As LongLong
    If Msg = 16 Then Exit Function                 ' WM_CLOSE, which others send to end the program: a conversation ends with its control
    If Msg < DDE_INITIATE Or Msg > DDE_EXECUTE Then EndProc = Win32.DefWindowProcW(hWnd, Msg, W, L): Exit Function
    at = Win32.GetWindowLongPtrW(hWnd, -21)
    If at = 0 Then
        ' this side has ended it: the window waits for the other's last word
        If Msg = DDE_TERMINATE Then Win32.DestroyWindow hWnd Else Refuse hWnd, Msg, W, L
        Exit Function
    End If
    Select Case Win32.GetWindowLongPtrW(hWnd, 0)
    Case 1: AtLink LinkAt(at), hWnd, Msg, W, L
    Case 2: If Msg = DDE_INITIATE Then SourceAt(at).Called W, L And 65535, HighPart(L)
    Case 3: AtTalk TalkAt(at), hWnd, Msg, W, L
    End Select
End Function

' This side ends the conversation of hWnd.
Public Sub EndTalk(ByVal hWnd As LongLong, ByVal Partner As LongLong)
    Win32.SetWindowLongPtrW hWnd, -21, 0
    If Win32.PostMessageW(Partner, DDE_TERMINATE, hWnd, 0) = 0 Then Win32.DestroyWindow hWnd
End Sub

' The other side has.
Private Sub EndedByOther(ByVal hWnd As LongLong, ByVal Partner As LongLong)
    Win32.SetWindowLongPtrW hWnd, -21, 0
    Win32.PostMessageW Partner, DDE_TERMINATE, hWnd, 0
    Win32.DestroyWindow hWnd
End Sub

' What came for a conversation that is over goes back or away.
Private Sub Refuse(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong)
    Dim lo As LongLong, hi As LongLong
    Parts Msg, L, lo, hi
    Select Case Msg
    Case DDE_DATA
        If lo <> 0 Then DropBlock lo
        DropAtom hi
    Case DDE_ACK
        DropAnswered hi
    End Select
End Sub

' ---------------------------------------------------------------- atoms, parameters, blocks

' The upper half of a parameter of 32 bits. (From a 32-bit program it is negative, and \ would round it the wrong way.)
Private Function HighPart(ByVal L As LongLong) As Long
    HighPart = (L And 4294901760^) \ 65536
End Function

Public Function AtomOf(ByVal Text As String) As Long
    If Text <> "" Then AtomOf = GlobalAddAtomW(StrPtr(Left$(Text, 255))) And 65535
End Function

Public Function AtomText(ByVal Atom As Long) As String
    Dim n As Long
    AtomText = String$(256, 0)
    If Atom <> 0 Then n = GlobalGetAtomNameW(Atom, StrPtr(AtomText), 256)
    AtomText = Left$(AtomText, n)
End Function

Private Sub DropAtom(ByVal Atom As LongLong)
    Dim k As Long
    If Atom > 0 And Atom < 65536 Then k = GlobalDeleteAtom(Atom)
End Sub

' What an answer was about: an item, or the memory with a command.
Private Sub DropAnswered(ByVal Hi As LongLong)
    If Hi > 0 And Hi < 65536 Then DropAtom Hi Else If Hi <> 0 Then GlobalFree Hi
End Sub

Private Sub Parts(ByVal Msg As Long, ByVal L As LongLong, ByRef Lo As LongLong, ByRef Hi As LongLong)
    Dim k As Long
    k = UnpackDDElParam(Msg, L, VarPtr(Lo), VarPtr(Hi))
    k = FreeDDElParam(Msg, L)
End Sub

' Posts a message with two parameters; False when the other side is gone.
Private Function Tell(ByVal ToWindow As LongLong, ByVal Msg As Long, ByVal From As LongLong, ByVal Lo As LongLong, ByVal Hi As LongLong) As Boolean
    Dim p As LongLong, k As Long
    p = PackDDElParam(Msg, Lo, Hi)
    Tell = Win32.PostMessageW(ToWindow, Msg, From, p) <> 0
    If Not Tell Then k = FreeDDElParam(Msg, p)
End Function

' The formats whose block holds a handle and not the bytes themselves.
Private Function ByHandle(ByVal Code As Long) As Boolean
    ByHandle = (Code = 2 Or Code = 3 Or Code = 8 Or Code = 14)
End Function

' The handle in a block with N bytes at P. A 32-bit program puts only 4 bytes there, and those of GDI have no more anywhere.
Private Function HandleIn(ByVal P As LongLong, ByVal N As LongLong, ByVal Code As Long) As LongLong
    If N >= 8 And Code <> 2 And Code <> 14 Then
        HandleIn = MemLongLong(P)
    ElseIf N >= 4 Then
        HandleIn = MemLong(P)
    End If
End Function

' A block of memory with Value in a format, 0: it cannot be had in that one.
Private Function BlockOf(ByVal Flags As Long, ByVal Code As Long, ByVal Value As Variant) As LongLong
    Dim h As LongLong, p As LongLong, q As LongLong, n As LongLong
    If Code <> 0 And Not IsEmpty(Value) Then
        h = Transfers.HandleOf(Value, Code)
        If h = 0 Then Exit Function
        If ByHandle(Code) Then n = 8 Else n = GlobalSize(h)
    End If
    BlockOf = GlobalAlloc(8258, 4 + n)             ' GMEM_MOVEABLE, GMEM_ZEROINIT, GMEM_DDESHARE
    If BlockOf = 0 Then RaiseNumber 7
    p = GlobalLock(BlockOf)
    MemLong(p) = (Flags And 65535) Or Code * 65536
    If h <> 0 Then
        If ByHandle(Code) Then
            MemLongLong(p + 4) = h
        Else
            q = GlobalLock(h)
            MemCopy p + 4, q, n
            GlobalUnlock h
            GlobalFree h
        End If
    End If
    GlobalUnlock BlockOf
End Function

' The value in a block; Empty: none that is known.
Private Function ValueIn(ByVal Block As LongLong, ByRef Flags As Long) As Variant
    Dim p As LongLong, q As LongLong, h As LongLong, n As LongLong, code As Long
    p = GlobalLock(Block)
    If p = 0 Then Exit Function
    Flags = MemInteger(p) And 65535
    code = MemInteger(p + 2) And 65535
    n = GlobalSize(Block) - 4
    On Error Resume Next                           ' (a picture that is none)
    If ByHandle(code) Then
        h = HandleIn(p + 4, n, code)
        If h <> 0 Then Set ValueIn = Transfers.ValueOf(h, code)
    ElseIf (code = 1 Or code = 13 Or code = 7) And n > 0 Then
        h = GlobalAlloc(66, n + 2)
        q = GlobalLock(h)
        MemCopy q, p + 4, n
        GlobalUnlock h
        ValueIn = TextAt(h, code)
        GlobalFree h
    End If
    GlobalUnlock Block
End Function

Private Sub DropBlock(ByVal Block As LongLong)
    Dim p As LongLong, h As LongLong, q As LongLong, code As Long, k As Long
    p = GlobalLock(Block)
    If p <> 0 Then
        code = MemInteger(p + 2) And 65535
        If ByHandle(code) Then h = HandleIn(p + 4, GlobalSize(Block) - 4, code)
        GlobalUnlock Block
        If h <> 0 Then
            Select Case code
            Case 2: k = DeleteObject(h)
            Case 14: k = DeleteEnhMetaFile(h)
            Case 3
                q = GlobalLock(h)
                If q <> 0 Then k = DeleteMetaFile(MemLongLong(q + 16)): GlobalUnlock h
                GlobalFree h
            Case Else: GlobalFree h
            End Select
        End If
    End If
    GlobalFree Block
End Sub

' The text at a handle, up to its end.
Private Function TextAt(ByVal Handle As LongLong, ByVal Code As Long) As String
    If Code = 13 Then TextAt = Transfers.TextOf(Handle) Else TextAt = Transfers.ValueOf(Handle, 1)
End Function

' The format for texts between two windows.
Private Function TextCode(ByVal Partner As LongLong) As Long
    TextCode = IIf(IsWindowUnicode(Partner) <> 0, 13, 1)
End Function

' ---------------------------------------------------------------- the side that shows the value (DdeLink)

Private Function TopWindow(ByVal hWnd As LongPtr, ByVal Unused As LongPtr) As Long
    If mTopCount Mod 256 = 0 Then ReDim Preserve mTops(0 To mTopCount + 255)
    mTops(mTopCount) = hWnd
    mTopCount = mTopCount + 1
    TopWindow = 1
End Function

' Looks for the application and its topic ("": any). The first source that answers is taken. 0 or the number of the error.
Public Function LinkCall(ByVal L As DdeLink, ByVal Application As String, ByVal Topic As String) As Long
    Dim h As LongLong, a As Long, t As Long, r As LongLong, one As LongLong, tops() As LongLong, n As Long, i As Long
    mTopCount = 0
    n = EnumWindows(AddressOf TopWindow, 0)
    n = mTopCount: tops = mTops: Erase mTops
    h = EndWindow(1, ObjPtr(L))
    L.Partner = 0
    a = AtomOf(Application): t = AtomOf(Topic)
    ' (a program that hangs is left out; the answer comes while this waits)
    For i = 0 To n - 1
        one = SendMessageTimeoutW(tops(i), DDE_INITIATE, h, a Or CLngLng(t) * 65536, 2, 1000, VarPtr(r))
        If L.Partner <> 0 Then Exit For
    Next
    DropAtom a: DropAtom t
    If L.Partner <> 0 Then L.Talk = h: Exit Function
    Win32.SetWindowLongPtrW h, -21, 0
    Win32.DestroyWindow h
    LinkCall = 282
End Function

Public Sub LinkHang(ByVal L As DdeLink)
    Dim h As LongLong
    h = L.Talk
    L.Talk = 0
    If h <> 0 Then EndTalk h, L.Partner
    L.Partner = 0
End Sub

' Waits for the source's answer as long as LinkTimeout says. Meanwhile only messages of conversations are handled.
Private Function Await(ByVal L As DdeLink) As Long
    Dim began As LongLong, left1 As LongLong, msg(0 To 5) As LongLong, k As Long
    began = SysMilliseconds()
    Do While L.Answer = 0
        If ProjectCarried Then CarryServe                                   ' (the partner may be another thread of this program, which needs this one)
        If L.Talk = 0 Then Await = 292: Exit Function
        If Win32.IsWindow(L.Partner) = 0 Then
            Win32.DestroyWindow L.Talk
            L.Ended
            Await = 292: Exit Function
        End If
        left1 = 1000
        If L.Timeout >= 0 Then
            left1 = began + L.Timeout * 100^ - SysMilliseconds()
            If left1 <= 0 Then L.Late = L.Late + 1: Await = 286: Exit Function
            If left1 > 1000 Then left1 = 1000
        End If
        If Win32.PeekMessageW(VarPtr(msg(0)), 0, DDE_INITIATE, DDE_EXECUTE, 1) <> 0 Then
            Win32.DispatchMessageW VarPtr(msg(0))
        Else
            k = MsgWaitForMultipleObjects(0, 0, 0, left1, &H48)             ' QS_POSTMESSAGE, QS_SENDMESSAGE
        End If
    Loop
    If L.Answer = 2 Then Await = 285
    If L.Answer = 3 Then Await = 288
End Function

' Asks for the item; L.Fetched gets it, and L.Code the format.
Public Function LinkAsk(ByVal L As DdeLink, ByVal Item As String) As Long
    Dim codes As Variant, i As Long, a As Long
    If L.WantsPicture Then
        codes = Array(14, 3, 2, 8)
    ElseIf TextCode(L.Partner) = 13 Then
        codes = Array(13, 1)
    Else
        codes = Array(1)
    End If
    For i = 0 To UBound(codes)
        a = AtomOf(Item)
        L.Answer = 0
        If Win32.PostMessageW(L.Partner, DDE_REQUEST, L.Talk, codes(i) Or CLngLng(a) * 65536) = 0 Then DropAtom a
        LinkAsk = Await(L)
        If LinkAsk = 0 Then L.Code = codes(i)
        If LinkAsk <> 285 Then Exit Function
    Next
End Function

' The source is to tell when the item changes.
Public Function LinkFollow(ByVal L As DdeLink, ByVal Item As String, ByVal Bare As Boolean) As Long
    Dim a As Long, b As LongLong
    a = AtomOf(Item)
    b = BlockOf(IIf(Bare, F_LATER, 0), L.Code, Empty)
    L.Answer = 0
    If Not Tell(L.Partner, DDE_ADVISE, L.Talk, b, a) Then DropAtom a
    LinkFollow = Await(L)
    If LinkFollow = 285 Then GlobalFree b
End Function

Public Sub LinkLetGo(ByVal L As DdeLink, ByVal Item As String)
    Dim a As Long, e As Long
    a = AtomOf(Item)
    L.Answer = 0
    If Win32.PostMessageW(L.Partner, DDE_UNADVISE, L.Talk, CLngLng(a) * 65536) = 0 Then DropAtom a
    e = Await(L)
End Sub

Public Function LinkPokeIt(ByVal L As DdeLink, ByVal Item As String, ByVal Value As Variant) As Long
    Dim codes As Variant, i As Long, a As Long, b As LongLong, p As StdPicture
    LinkPokeIt = 285
    If IsObject(Value) Then
        Set p = Value
        If p Is Nothing Then Exit Function
        codes = Array(14, 3, 2, 8)
        If p.Type <> vbPicTypeEMetafile Then codes(0) = 0
        If p.Type <> vbPicTypeMetafile Then codes(1) = 0
        If p.Type = 0 Then Exit Function
    Else
        codes = Array(TextCode(L.Partner), 1)
        If codes(0) = 1 Then codes(1) = 0
    End If
    For i = 0 To UBound(codes)
        If codes(i) <> 0 Then
            a = AtomOf(Item)
            b = BlockOf(F_FREE, codes(i), Value)
            L.Answer = 0
            If Not Tell(L.Partner, DDE_POKE, L.Talk, b, a) Then DropAtom a
            LinkPokeIt = Await(L)
            If LinkPokeIt = 285 Then DropBlock b
            If LinkPokeIt <> 285 Then Exit Function
        End If
    Next
End Function

Public Function LinkCommand(ByVal L As DdeLink, ByVal Command As String) As Long
    Dim h As LongLong
    h = Transfers.HandleOf(Command, TextCode(L.Partner))
    L.Answer = 0
    If Win32.PostMessageW(L.Partner, DDE_EXECUTE, L.Talk, h) = 0 Then GlobalFree h
    LinkCommand = Await(L)
End Function

' An answer, unless it is one that LinkTimeout did not wait for.
Private Function InTime(ByVal L As DdeLink) As Boolean
    If L.Late > 0 Then L.Late = L.Late - 1 Else InTime = True
End Function

Private Sub AtLink(ByVal O As DdeLink, ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong)
    Dim lo As LongLong, hi As LongLong, flags As Long, v As Variant
    Select Case Msg
    Case DDE_ACK
        If O.Talk = 0 Then
            ' a source says that it is there (sent, not posted)
            DropAtom L And 65535: DropAtom HighPart(L)
            If O.Partner <> 0 Then
                Win32.PostMessageW W, DDE_TERMINATE, hWnd, 0
            Else
                O.Partner = W
            End If
            Exit Sub
        End If
        Parts Msg, L, lo, hi
        DropAnswered hi
        If InTime(O) Then O.Answer = IIf((lo And F_YES) <> 0, 1, IIf((lo And F_LATER) <> 0, 3, 2))
    Case DDE_DATA
        Parts Msg, L, lo, hi
        If lo = 0 Then
            DropAtom hi
            O.Told
            Exit Sub
        End If
        v = Empty
        TakeValue v, ValueIn(lo, flags)
        If (flags And F_YES) <> 0 Then
            If Not Tell(W, DDE_ACK, hWnd, F_YES, hi) Then DropAtom hi
        Else
            DropAtom hi
        End If
        If (flags And F_FREE) <> 0 Then DropBlock lo
        If (flags And F_ASKED) <> 0 Then
            If InTime(O) Then O.Fetched v: O.Answer = 1
        Else
            O.Came v
        End If
    Case DDE_TERMINATE
        If W <> O.Partner Then Exit Sub
        EndedByOther hWnd, W
        O.Ended
    End Select
End Sub

Private Sub TakeValue(ByRef Into As Variant, ByVal Value As Variant)
    If IsObject(Value) Then Set Into = Value Else Into = Value
End Sub

' ---------------------------------------------------------------- the side that has the value (DdeSource, DdeTalk)

Public PerThread DdeSources As Collection             ' the DdeSources of this thread's forms

' The form with this address lets others have its values, or no more (Last: it is unloaded).
Public Sub DdeStart(ByVal FormAt As LongLong)
    Dim s As DdeSource
    LinkProc = AddressOf Links.LinkTell
    Set s = DdeOf(FormAt)
    If s Is Nothing Then
        If DdeSources Is Nothing Then Set DdeSources = New Collection
        Set s = New DdeSource
        s.Start FormAt
        DdeSources.Add s
    End If
    s.IsOpen = True
End Sub

Public Function DdeOf(ByVal FormAt As LongLong) As DdeSource
    Dim s As DdeSource
    If DdeSources Is Nothing Then Exit Function
    For Each s In DdeSources
        If s.FormAddress = FormAt Then Set DdeOf = s: Exit Function
    Next
End Function

' LinkMode becomes 0, or LinkTopic another: its conversations end. (After that it still says to its form that somebody called: error 6.)
Public Sub DdeClose(ByVal FormAt As LongLong, ByVal StaysOpen As Boolean)
    Dim s As DdeSource
    Set s = DdeOf(FormAt)
    If s Is Nothing Then Exit Sub
    s.IsOpen = StaysOpen
    s.EndAll True
End Sub

Public Sub DdeGone(ByVal FormAt As LongLong)
    Dim i As Long, s As DdeSource
    If DdeSources Is Nothing Then Exit Sub
    For i = DdeSources.Count To 1 Step -1
        Set s = DdeSources(i)
        If s.FormAddress = FormAt Then s.Finish: DdeSources.Remove i
    Next
End Sub

' The control at At has another value (or LinkSend).
Public Sub DdeTold(ByVal At As LongLong)
    Dim s As DdeSource, i As Long
    If DdeSources Is Nothing Then Exit Sub
    If mHolds > 0 Then
        For i = 0 To mHeldCount - 1
            If mHeld(i) = At Then Exit Sub
        Next
        ReDim Preserve mHeld(0 To mHeldCount)
        mHeld(mHeldCount) = At
        mHeldCount = mHeldCount + 1
        Exit Sub
    End If
    For Each s In DdeSources
        s.Altered At
    Next
End Sub

Private Sub LetHeld()
    Dim now1() As LongLong, n As Long, i As Long
    mHolds = mHolds - 1
    If mHolds > 0 Or mHeldCount = 0 Then Exit Sub
    n = mHeldCount: now1 = mHeld
    mHeldCount = 0
    For i = 0 To n - 1
        DdeTold now1(i)
    Next
End Sub

Public Sub DdeAnswer(ByVal Client As LongLong, ByVal hWnd As LongLong, ByVal Application As String, ByVal Topic As String)
    Dim a As Long, t As Long, r As LongLong
    a = AtomOf(Application): t = AtomOf(Topic)
    r = Win32.SendMessageW(Client, DDE_ACK, hWnd, a Or CLngLng(t) * 65536)
End Sub

' The control's value for the other side: with the value or only that it has changed.
Public Sub DdePush(ByVal T As DdeTalk, ByVal hWnd As LongLong, ByVal Item As String, ByVal At As LongLong, ByVal Code As Long, ByVal Bare As Boolean)
    Dim a As Long, b As LongLong
    If Not Bare Then b = BlockOf(F_FREE, Code, ValueFor(At, Code)): If b = 0 Then Exit Sub
    a = AtomOf(Item)
    If Not Tell(T.Partner, DDE_DATA, hWnd, b, a) Then
        DropAtom a
        If b <> 0 Then DropBlock b
    End If
End Sub

' The value of the control in a format, Empty: it has none in that one.
Private Function ValueFor(ByVal At As LongLong, ByVal Code As Long) As Variant
    Dim c As Control, p As StdPicture
    If At = 0 Then Exit Function
    Set c = VisualAt(At)
    If c.OleKind = 4 Then
        If Not ByHandle(Code) Then Exit Function
        Set p = c.LinkPicture
        If p Is Nothing Then Exit Function
        If p.Type = 0 Then Exit Function
        If Code = 14 And p.Type <> vbPicTypeEMetafile Then Exit Function
        If Code = 3 And p.Type <> vbPicTypeMetafile Then Exit Function
        Set ValueFor = p
    ElseIf Code = 1 Or Code = 13 Then
        ValueFor = c.BoundValue
    End If
End Function

Private Sub AtTalk(ByVal O As DdeTalk, ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong)
    Dim lo As LongLong, hi As LongLong, b As LongLong, p As LongLong, code As Long, flags As Long, v As Variant, at As LongLong, ok As Boolean
    If W <> O.Partner Then Exit Sub
    If Msg = DDE_TERMINATE Then
        EndedByOther hWnd, W
        O.Ended
        Exit Sub
    End If
    If Msg = DDE_EXECUTE Then
        TakeCommand O, hWnd, W, L
        Exit Sub
    End If
    Parts Msg, L, lo, hi
    Select Case Msg
    Case DDE_REQUEST
        at = O.ItemAt(AtomText(hi))
        TakeValue v, ValueFor(at, lo)
        If Not IsEmpty(v) Then b = BlockOf(F_FREE Or F_ASKED, lo, v)
        If b <> 0 Then
            If Not Tell(W, DDE_DATA, hWnd, b, hi) Then DropAtom hi: DropBlock b
        Else
            Reply W, hWnd, False, hi
        End If
    Case DDE_ADVISE
        p = GlobalLock(lo)
        If p <> 0 Then
            flags = MemInteger(p) And 65535
            code = MemInteger(p + 2) And 65535
            GlobalUnlock lo
        End If
        at = O.ItemAt(AtomText(hi))
        ok = Not IsEmpty(ValueFor(at, code))
        If ok Then O.Follow AtomText(hi), at, code, (flags And F_LATER) <> 0: GlobalFree lo
        Reply W, hWnd, ok, hi
    Case DDE_UNADVISE
        O.LetGo AtomText(hi)
        Reply W, hWnd, True, hi
    Case DDE_POKE
        at = O.ItemAt(AtomText(hi))
        TakeValue v, ValueIn(lo, flags)
        mHolds = mHolds + 1
        ok = O.Poked(at, v)
        If ok And (flags And F_FREE) <> 0 Then DropBlock lo
        Reply W, hWnd, ok, hi
        LetHeld
    Case DDE_ACK
        DropAnswered hi
    End Select
End Sub

Private Sub Reply(ByVal Partner As LongLong, ByVal hWnd As LongLong, ByVal Yes As Boolean, ByVal About As LongLong)
    If Not Tell(Partner, DDE_ACK, hWnd, IIf(Yes, F_YES, 0), About) Then DropAtom About
End Sub

Private Sub TakeCommand(ByVal O As DdeTalk, ByVal hWnd As LongLong, ByVal W As LongLong, ByVal H As LongLong)
    Dim s As String, ok As Boolean
    s = TextAt(H, TextCode(W))
    mHolds = mHolds + 1
    ok = O.Command(s)
    ' (the program may have ended the conversation)
    If Not Tell(W, DDE_ACK, hWnd, IIf(ok, F_YES, 0), H) Then ok = False
    LetHeld
End Sub
