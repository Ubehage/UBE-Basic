VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "XSelection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' How X11's programs give each other data: a "selection" has an owner (a window), and who wants the data asks that to put it, as a target of
' his choice, in a property of a window of his own. What is large goes in pieces (INCR). This is both sides of it, for one connection and one
' of its windows; the clipboard (SysClip.bas) and drag and drop (OleDrag.bas) say what there is to give and how to wait.
Option Explicit

Private Const CHUNK As LongLong = 240000          ' bytes at a time: every X server takes that much in one request
Private Const PATIENCE As Long = 5000             ' milliseconds without any answer until the other side counts as dead

Private Type Going                                ' data on its way to another program's window, in pieces
    Window As LongLong
    Prop As LongLong
    Kind As LongLong
    P As LongLong
    N As LongLong
    At As LongLong
    Last As LongLong                              ' when a piece was taken
End Type
Private mGoing() As Going
Private mGoingCount As Long

Private mNames() As String                        ' the numbers X has for names
Private mAtoms() As LongLong
Private mAtomCount As Long

Private mDpy As LongLong
Private mWnd As LongLong
Private mWhich As LongLong
Private mSince As LongLong                        ' X's time from which on this program is the owner
Private mStops As Boolean

' what is being read
Private mAsked As LongLong                        ' the target, and the property it is to come in
Private mPlace As LongLong
Private mTurn As Long
Private mAnswer As Long                           ' 0 none yet, 1 it is there, 2 refused
Private mPiece As Boolean                         ' something new stands in the property
Private mFrom As LongLong                         ' the selection, and the window that has it
Private mOwner As LongLong
Private mOwnerGone As Boolean
Private mSaves As Boolean                         ' another program takes all of the content over: a wait lasts as long as it goes on
Private mGaveAt As LongLong

Friend Sub Start(ByVal Dpy As LongLong, ByVal Window As LongLong, ByVal Name As String)
    mDpy = Dpy
    mWnd = Window
    mWhich = AtomOf(Name)
End Sub

Friend Property Get Dpy() As LongLong
    Dpy = mDpy
End Property

Friend Property Get Window() As LongLong
    Window = mWnd
End Property

' The number of a name.
Friend Function AtomOf(ByVal Name As String) As LongLong
    Dim i As Long, b As LongLong, n As LongLong
    For i = 0 To mAtomCount - 1
        If mNames(i) = Name Then AtomOf = mAtoms(i): Exit Function
    Next
    b = Utf8Of(Name, n)
    AtomOf = XLib.XInternAtom(mDpy, b, 0)
    MemFree b
    ReDim Preserve mNames(0 To i): ReDim Preserve mAtoms(0 To i)
    mNames(i) = Name: mAtoms(i) = AtomOf
    mAtomCount = i + 1
End Function

' ---------------------------------------------------------------- what each use says itself

' The formats there are to give.
Friend Property Get CodeCount() As Long
End Property

Friend Function CodeAt(ByVal At As Long) As Long
End Function

' The program's own bytes in a format, as Transfers.Packed makes them, in a new block; 0 when there are none.
Friend Function BytesOf(ByVal Code As Long, ByRef N As LongLong) As LongLong
End Function

' Waits up to Milliseconds for events and has them dealt with (OnEvent).
Friend Sub Await(ByVal Milliseconds As Long)
End Sub

' ---------------------------------------------------------------- the owner's side

' This program is the owner from now on; Time: X's.
Friend Function Own(ByVal Time As LongLong) As Boolean
    mSince = Time
    XLib.XSetSelectionOwner mDpy, mWhich, mWnd, Time
    Own = IsOwner()
End Function

' And no more. With the time from which on it was the owner: X refuses whoever then takes the selection with an earlier time than the last one that it
' was told, and the press that begins the next drag may be older than this moment.
Friend Sub Disown()
    XLib.XSetSelectionOwner mDpy, mWhich, 0, mSince
End Sub

Friend Function IsOwner() As Boolean
    IsOwner = XLib.XGetSelectionOwner(mDpy, mWhich) = mWnd
End Function

' When another program was given something last.
Friend Property Get GaveAt() As LongLong
    GaveAt = mGaveAt
End Property

' Another program wants the data: P is its event. It gets an answer in every case.
Private Sub Answer(ByVal P As LongLong)
    Dim e(0 To 23) As LongLong, prop As LongLong
    prop = MemLongLong(P + 64)
    If prop = 0 Then prop = MemLongLong(P + 56)                    ' (an old program: the target's name is the property's)
    MemLong(VarPtr(e(0))) = 31                                     ' SelectionNotify
    e(4) = MemLongLong(P + 40): e(5) = MemLongLong(P + 48): e(6) = MemLongLong(P + 56): e(8) = MemLongLong(P + 72)
    If Give(e(4), e(6), prop) Then e(7) = prop
    mGaveAt = SysMilliseconds()
    XLib.XSendEvent mDpy, e(4), 0, 0, VarPtr(e(0))
    XLib.XFlush mDpy
End Sub

' Puts what a target is in the property of the other's window. False: there is none.
Private Function Give(ByVal Window As LongLong, ByVal Target As LongLong, ByVal Prop As LongLong) As Boolean
    Dim v() As LongLong, n As Long, i As Long, code As Long, t As Variant, raw As LongLong, size As LongLong, p As LongLong
    On Error GoTo Failed                                           ' (there is no memory, or the program cannot give what it promised)
    Give = True
    Select Case Target
    Case AtomOf("TARGETS")
        n = TargetList(v)
        ReDim Preserve v(0 To n + 3)
        v(n) = Target: v(n + 1) = AtomOf("TIMESTAMP"): v(n + 2) = AtomOf("MULTIPLE"): v(n + 3) = AtomOf("SAVE_TARGETS")
        PutLongs Window, Prop, 4, v, n + 4                         ' (4: the type ATOM)
    Case AtomOf("TIMESTAMP")
        ReDim v(0 To 0)
        v(0) = mSince
        PutLongs Window, Prop, 19, v, 1                            ' (INTEGER)
    Case AtomOf("DELETE")                                         ' something dragged was moved: the program hears of it in OLECompleteDrag
        Give = mWhich = AtomOf("XdndSelection")
        If Give Then XLib.XChangeProperty mDpy, Window, Prop, AtomOf("NULL"), 32, 0, 0, 0
    Case AtomOf("SAVE_TARGETS")
        XLib.XChangeProperty mDpy, Window, Prop, AtomOf("NULL"), 32, 0, 0, 0
    Case AtomOf("MULTIPLE")                                        ' pairs of a target and a property; what fails gets the property 0
        n = LongsAt(Window, Prop, v)
        For i = 0 To n - 2 Step 2
            If v(i) = Target Then v(i + 1) = 0
            If v(i + 1) <> 0 Then If Not Give(Window, v(i), v(i + 1)) Then v(i + 1) = 0
        Next
        If n = 0 Then Give = False Else PutLongs Window, Prop, AtomOf("ATOM_PAIR"), v, n
    Case Else
        For i = 0 To CodeCount - 1
            code = CodeAt(i)
            For Each t In Split(OfferedAs(code), " ")
                If AtomOf(t) = Target Then
                    raw = BytesOf(code, size)
                    If raw = 0 Then Give = False: Exit Function
                    p = Converted(raw, size, code, t, size)
                    MemFree raw
                    Send Window, Prop, IIf(t = "TEXT", AtomOf("UTF8_STRING"), Target), p, size
                    Exit Function
                End If
            Next
        Next
        Give = False
    End Select
    Exit Function
Failed:
    ErrClear
    Give = False
End Function

' The targets of all formats there are; how many.
Friend Function TargetList(V() As LongLong) As Long
    Dim i As Long, t As Variant
    ReDim V(0 To CodeCount * 8)
    For i = 0 To CodeCount - 1
        For Each t In Split(OfferedAs(CodeAt(i)), " ")
            V(TargetList) = AtomOf(t)
            TargetList = TargetList + 1
        Next
    Next
End Function

Private Sub PutLongs(ByVal Window As LongLong, ByVal Prop As LongLong, ByVal Kind As LongLong, V() As LongLong, ByVal Count As Long)
    XLib.XChangeProperty mDpy, Window, Prop, Kind, 32, 0, VarPtr(V(0)), Count
End Sub

' The block at P, N bytes, goes to a property: at once, or in pieces.
Private Sub Send(ByVal Window As LongLong, ByVal Prop As LongLong, ByVal Kind As LongLong, ByVal P As LongLong, ByVal N As LongLong)
    Dim size(0 To 0) As LongLong, i As Long
    If N <= CHUNK Then
        XLib.XChangeProperty mDpy, Window, Prop, Kind, 8, 0, P, N
        MemFree P
        Exit Sub
    End If
    For i = mGoingCount - 1 To 0 Step -1                           ' (it asks again for what it did not take)
        If mGoing(i).Window = Window And mGoing(i).Prop = Prop Then Drop i
    Next
    ReDim Preserve mGoing(0 To mGoingCount)
    mGoing(mGoingCount).Window = Window: mGoing(mGoingCount).Prop = Prop: mGoing(mGoingCount).Kind = Kind
    mGoing(mGoingCount).P = P: mGoing(mGoingCount).N = N: mGoing(mGoingCount).At = 0
    mGoing(mGoingCount).Last = SysMilliseconds()
    mGoingCount = mGoingCount + 1
    Listen Window
    size(0) = IIf(N > &H7FFFFFFF, &H7FFFFFFF^, N)
    PutLongs Window, Prop, AtomOf("INCR"), size, 1
End Sub

' A property of another program's window was deleted: that piece is taken, and the next one goes. The last one is empty.
Private Sub Taken(ByVal Window As LongLong, ByVal Prop As LongLong)
    Dim i As Long, n As LongLong
    For i = 0 To mGoingCount - 1
        If mGoing(i).Window = Window And mGoing(i).Prop = Prop Then Exit For
    Next
    If i = mGoingCount Then Exit Sub
    n = mGoing(i).N - mGoing(i).At
    If n > CHUNK Then n = CHUNK
    XLib.XChangeProperty mDpy, Window, Prop, mGoing(i).Kind, 8, 0, mGoing(i).P + mGoing(i).At, n
    XLib.XFlush mDpy
    mGoing(i).At = mGoing(i).At + n
    mGaveAt = SysMilliseconds()
    mGoing(i).Last = mGaveAt
    If n = 0 Then Drop i
End Sub

Private Sub Drop(ByVal At As Long)
    Dim w As LongLong
    w = mGoing(At).Window
    MemFree mGoing(At).P
    mGoingCount = mGoingCount - 1
    mGoing(At) = mGoing(mGoingCount)
    Listen w
End Sub

' Hears of another program's window what matters now: when a piece is taken, when the window is closed.
Private Sub Listen(ByVal Window As LongLong)
    Dim i As Long, mask As LongLong
    If Window = mOwner Then mask = &H20000                         ' StructureNotifyMask
    For i = 0 To mGoingCount - 1
        If mGoing(i).Window = Window Then mask = &H420000          ' and PropertyChangeMask
    Next
    XLib.XSelectInput mDpy, Window, mask
End Sub

' Gives up what the others do not take any more. How long until that is to be looked at again; -1: nothing is on its way.
Friend Function Tidy() As Long
    Dim i As Long, now As LongLong, rest As LongLong
    Tidy = -1
    If mGoingCount = 0 Then Exit Function
    now = SysMilliseconds()
    For i = mGoingCount - 1 To 0 Step -1
        rest = mGoing(i).Last + PATIENCE - now
        If rest <= 0 Then
            Drop i
        ElseIf Tidy < 0 Or rest < Tidy Then
            Tidy = rest
        End If
    Next
End Function

' ---------------------------------------------------------------- events

' Deals with the event of X at P, when it has to do with this.
Friend Sub OnEvent(ByVal P As LongLong)
    Dim i As Long
    Select Case MemLong(P)
    Case 17                                                        ' DestroyNotify
        If MemLongLong(P + 40) = mOwner Then mOwnerGone = True
        For i = mGoingCount - 1 To 0 Step -1
            If mGoing(i).Window = MemLongLong(P + 40) Then Drop i
        Next
    Case 28                                                        ' PropertyNotify
        If MemLongLong(P + 32) <> mWnd Then
            If MemLong(P + 56) = 1 Then Taken MemLongLong(P + 32), MemLongLong(P + 40)
        ElseIf MemLongLong(P + 40) = mPlace And MemLong(P + 56) = 0 Then
            mPiece = True
        End If
    Case 30                                                        ' SelectionRequest
        If MemLongLong(P + 48) = mWhich Then Answer P
    Case 31                                                        ' SelectionNotify
        If MemLongLong(P + 40) = mFrom And MemLongLong(P + 48) = mAsked And mAsked <> 0 Then
            If MemLongLong(P + 56) = 0 Then
                mAnswer = 2
            ElseIf MemLongLong(P + 56) = mPlace Then
                mAnswer = 1: mPiece = False
            End If
        End If
    End Select
End Sub

' ---------------------------------------------------------------- the reader's side

' The program ends: whatever is waited for is given up.
Friend Sub Halt()
    mStops = True
End Sub

' Waits until an answer (or with Piece a new piece) is there. False when that takes longer than Milliseconds, or the owner is gone.
Private Function Comes(ByVal Piece As Boolean, ByVal Milliseconds As Long) As Boolean
    Dim last As LongLong, rest As LongLong, ends As LongLong
    last = SysMilliseconds() + Milliseconds
    ends = last + 9000
    Do
        If Piece Then Comes = mPiece Else Comes = mAnswer <> 0
        If Comes Then Exit Function
        If mSaves And mGaveAt + Milliseconds > last Then last = mGaveAt + Milliseconds: If last > ends Then last = ends
        rest = last - SysMilliseconds()
        If rest <= 0 Or mOwnerGone Or mStops Then Exit Function
        Await rest
    Loop
End Function

' Asks the owner for a target: 1 there it is (P: a new block, N bytes), 2 it is refused, 0 no answer. First: how long to wait for one.
Friend Function Read(ByVal Target As LongLong, ByVal Time As LongLong, ByVal First As Long, ByRef P As LongLong, ByRef N As LongLong) As Long
    Read = ReadFrom(mWhich, Target, Time, First, P, N)
End Function

' Has the desktop's clipboard manager take all of the content over; false when there is none, or it does not do it.
Friend Function Save() As Boolean
    Dim p As LongLong, n As LongLong
    mStops = False
    mSaves = True
    Save = ReadFrom(AtomOf("CLIPBOARD_MANAGER"), AtomOf("SAVE_TARGETS"), 0, 1000, p, n) = 1
    If p <> 0 Then MemFree p
End Function

Private Function ReadFrom(ByVal Selection As LongLong, ByVal Target As LongLong, ByVal Time As LongLong, ByVal First As Long, _
    ByRef P As LongLong, ByRef N As LongLong) As Long
    Dim v() As LongLong, kind As LongLong, data As LongLong, room As LongLong, nw As LongLong, k As LongLong
    P = 0: N = 0
    mAnswer = 0: mPiece = False: mOwnerGone = False
    mTurn = (mTurn + 1) And 15                                     ' (an answer that comes too late does not stand for the next one)
    mPlace = AtomOf("_UBE_READ_" & mTurn)
    mAsked = Target
    mFrom = Selection
    mOwner = XLib.XGetSelectionOwner(mDpy, mFrom)
    If mOwner = 0 Then ReadFrom = 2: GoTo Done
    If mOwner <> mWnd Then Listen mOwner                           ' its window goes when it ends
    If mSaves Then PutLongs mWnd, mPlace, 4, v, TargetList(v) Else XLib.XDeleteProperty mDpy, mWnd, mPlace
    XLib.XConvertSelection mDpy, mFrom, Target, mPlace, mWnd, Time
    If Not Comes(False, First) Then GoTo Done
    If mAnswer = 2 Then ReadFrom = 2: GoTo Done
    k = Fetch(P, kind)
    If kind <> AtomOf("INCR") Then N = k: ReadFrom = 1: GoTo Done
    MemFree P
    room = CHUNK * 4
    P = MemAlloc(room)
    Do
        If Not Comes(True, PATIENCE) Then MemFree P: P = 0: N = 0: GoTo Done
        mPiece = False
        k = Fetch(data, kind)
        If N + k > room Then
            room = room * 2 + k
            nw = MemAlloc(room)
            MemCopy nw, P, N
            MemFree P
            P = nw
        End If
        If k > 0 Then MemCopy P + N, data, k: N = N + k
        If data <> 0 Then MemFree data
    Loop Until k = 0 And kind <> 0
    ReadFrom = 1
Done:
    XLib.XDeleteProperty mDpy, mWnd, mPlace
    mAsked = 0: mPlace = 0
    kind = mOwner: mOwner = 0
    If kind <> 0 And kind <> mWnd Then Listen kind
End Function

' Takes what stands in the property: a new block; how many bytes. Kind 0: there is no property.
Private Function Fetch(ByRef P As LongLong, ByRef Kind As LongLong) As LongLong
    Dim form As Long, count As LongLong, after As LongLong, data As LongLong
    P = 0: Kind = 0
    If XLib.XGetWindowProperty(mDpy, mWnd, mPlace, 0, &H1FFFFFFF, 1, 0, Kind, form, count, after, data) <> 0 Then Exit Function
    Fetch = count * IIf(form = 32, 8, form \ 8)                    ' (32 bits come as 64)
    P = MemAlloc(Fetch + 2)
    MemCopy P, data, Fetch
    If data <> 0 Then XLib.XFree data
End Function

' The targets that the owner has, in its order: how many; -1 when it does not answer, 0 also when it does not know TARGETS.
Friend Function ReadTargets(ByVal Time As LongLong, V() As LongLong) As Long
    Dim p As LongLong, n As LongLong
    Select Case Read(AtomOf("TARGETS"), Time, 1000, p, n)
    Case 0: ReadTargets = -1
    Case 1
        ReadTargets = n \ 8
        If ReadTargets > 0 Then ReDim V(0 To ReadTargets - 1): MemCopy VarPtr(V(0)), p, n
        MemFree p
    End Select
End Function

' This target can be read as a format.
Friend Function Fits(ByVal Target As LongLong, ByVal Code As Long) As Boolean
    Dim t As Variant
    For Each t In Split(ReadAs(Code), " ")
        If AtomOf(t) = Target Then Fits = True: Exit Function
    Next
End Function

' The name of the best target for a format among the Count in V; "" for none.
Friend Function BestFor(ByVal Code As Long, V() As LongLong, ByVal Count As Long) As String
    Dim t As Variant, i As Long, a As LongLong
    For Each t In Split(ReadAs(Code), " ")
        a = AtomOf(t)
        For i = 0 To Count - 1
            If V(i) = a Then BestFor = t: Exit Function
        Next
    Next
End Function

' A property made of 32-bit numbers; how many.
Friend Function LongsAt(ByVal Window As LongLong, ByVal Prop As LongLong, V() As LongLong) As Long
    Dim kind As LongLong, form As Long, n As LongLong, after As LongLong, data As LongLong
    If XLib.XGetWindowProperty(mDpy, Window, Prop, 0, 65536, 0, 0, kind, form, n, after, data) <> 0 Then Exit Function
    If form = 32 And n > 0 Then
        ReDim V(0 To n - 1)
        MemCopy VarPtr(V(0)), data, n * 8
        LongsAt = n
    End If
    If data <> 0 Then XLib.XFree data
End Function
