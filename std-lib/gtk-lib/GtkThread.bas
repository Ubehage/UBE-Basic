Attribute VB_Name = "GtkThread"
' The one thread that GTK runs on (compiler/DESIGN.md "GTK has a thread of its own"). It runs GLib's loop and no code of the program. Every call of a
' Declare with "~" comes to GtkCross, which puts it into one queue for that thread; what GTK tells goes the other way, as a record in the queue
' of the thread that has the form (its home). That thread never waits for anybody, so each wait for it ends.
Option Explicit

' A call: the next one, what makes it (CodeGen.GtkWord), its block, how far it is, its kind, what wakes the caller, the caller's queue, and what GTK told
' meanwhile (the first and the last record). One that is not waited for (1) is in memory of its own: its block and its texts stand behind it.
Private Const CQ_WORD As Long = 8
Private Const CQ_BLOCK As Long = 16
Private Const CQ_DONE As Long = 24        ' 0 no, 1 yes, 2 no, and the caller sleeps
Private Const CQ_KIND As Long = 28
Private Const CQ_BELL As Long = 32        ' of kind 1: how many texts
Private Const CQ_HOME As Long = 40
Private Const CQ_TOLD As Long = 48
Private Const CQ_LAST As Long = 56
Private Const CQ_SIZE As Long = 64
Private Const SENT_MOST As Long = 2000    ' so many may be on their way without anybody waiting
Private Const SPINS As Long = 400
Private Const HOLD_MOST As Long = 50       ' milliseconds

' The queue of a home
Private Const HQ_LOCK As Long = 0
Private Const HQ_FIRST As Long = 8
Private Const HQ_LAST As Long = 16
Private Const HQ_RUNG As Long = 24
Private Const HQ_WINDOW As Long = 32
Private Const HQ_NEXT As Long = 40        ' among those that are free
Private Const HQ_INPUTS As Long = 48      ' how many events of GDK wait in it or are being done
Private Const HQ_WATCH As Long = 52       ' 1: a mouse button is held: its moves wait too
Private Const HQ_SIZE As Long = 56

' A record in it: the next one, whom it is for, what (GtkSignals), A, B, C, X, Y, a widget that it holds, its number, flags
Public Const GTKRING As Long = 32777      ' WM_APP + 9, to a thread's hidden window (FormData)
Private Const TIMES As Long = 1342177280  ' the numbers of its timers, above those of Timers.bas
Public Const RQ_OWNER As Long = 8
Public Const RQ_WHAT As Long = 16
Public Const RQ_A As Long = 24
Public Const RQ_B As Long = 32
Public Const RQ_C As Long = 40
Public Const RQ_X As Long = 48
Public Const RQ_Y As Long = 56
Public Const RQ_HELD As Long = 64         ' g_object_unref when it is done
Public Const RQ_TEXT As Long = 72         ' freed then
Public Const RQ_NUMBER As Long = 80
Public Const RQ_FLAGS As Long = 88        ' RF_...
Private Const RQ_SIZE As Long = 96

Public Const RF_LATEST As Long = 1        ' takes the place of one that is the last in the queue and of the same kind for the same owner
Public Const RF_YES As Long = 2           ' the answer to GTK is 1
Public Const RF_SOON As Long = 4          ' the library put it off itself (GtkPutOff)
Public Const RF_EVENT As Long = 8         ' A is an event of GDK, held
Public Const RF_SAME As Long = 16         ' with RF_LATEST: only when C is the same too

Private mState As Long                    ' 0 GTK does not run, 1 it starts, 2 it runs, 3 it has ended
Private mBlock As LongLong                ' the block of its thread
Private mHandle As LongLong
Private mFailed As Long                   ' why it did not start
Private mFailedText As String
Private mTop As LongLong                  ' calls that GTK's thread has not seen, the newest first
Private mNext As LongLong                 ' those that it has taken, the oldest first
Private mRung As Long                     ' it was told, or looks by itself
Private mNow As LongLong                  ' the call that is being made and waited for
Private mSent As Long                     ' how many are on their way that nobody waits for
Private mQuits As Long
Private mHolds As Long                    ' GtkHold: GTK is not to draw before the rest of a change has come
Private mHeldAt As LongLong               ' since when
Private mSpins As Long                    ' how often a thread looks before it sleeps (0 with one processor)
Private mFreeHomes As LongLong
Private mFreeLock As LongLong

Private PerFormThread mHome As LongLong   ' this thread's queue
Private PerFormThread mRests As LongLong  ' lists of records that are being done on this thread's stack: the first record, the next list
Private PerFormThread mNumber As LongLong
Public PerFormThread GtkPutOff As Long    ' how many records there are for what the library puts off to the next turn
Private PerFormThread mTimes As LongLong  ' the timers that run: records, chained

' ---------------------------------------------------------------- calls

Public Property Get OnGtk() As Boolean
    OnGtk = (ThreadBlock = mBlock)
End Property

' CodeGen.EmitGtkCall. Kind 1: it is not waited for.
Public Sub GtkCross(ByVal Word As LongLong, ByVal Block As LongLong, ByVal Count As Long, ByVal Kind As Long)
    Dim q(0 To 7) As LongLong, p As LongLong, i As Long, k As Long, n As Long
    If ThreadBlock = mBlock Then i = ComCall(Word, -1, Block): Exit Sub
    If Kind = 1 Then
        If AtomicAdd(mSent, 0) < SENT_MOST Then
            p = SysAlloc(CQ_SIZE + 16 * Count + 8)
            If p <> 0 Then
                For i = 1 To Count: MemLongLong(p + CQ_SIZE + 8 * i) = MemLongLong(Block + 8 * i): Next
                MemLong(p + CQ_KIND) = 1
                MemLongLong(p + CQ_WORD) = Word
                MemLongLong(p + CQ_BLOCK) = p + CQ_SIZE
                MemLongLong(p + CQ_BELL) = TakeTexts(p + CQ_SIZE, Count)
                AtomicAdd mSent, 1
                Push p
                Exit Sub
            End If
        End If
    End If
    q(1) = Word: q(2) = Block: q(5) = mHome
    Push VarPtr(q(0))
    For i = 1 To mSpins
        If AtomicAdd(MemLong(VarPtr(q(3))), 0) <> 0 Then Exit For
        For k = 1 To 4: n = n + k: Next
    Next
    If AtomicAdd(MemLong(VarPtr(q(3))), 0) = 0 Then GtkSys.Sleeps VarPtr(q(0)) + CQ_DONE, VarPtr(q(0)) + CQ_BELL
    If q(6) <> 0 Then DoTold q(6)
End Sub

' Procedure (AddressOf a function with one LongPtr) runs on GTK's thread with Block.
Public Sub GtkRun(ByVal Procedure As LongLong, ByVal Block As LongLong)
    GtkCross Procedure, Block, 0, 0
End Sub

Private Sub Push(ByVal P As LongLong)
    Dim was As LongLong
    Do
        was = AtomicAdd(mTop, 0)
        MemLongLong(P) = was
    Loop Until AtomicCompareExchange(mTop, P, was) = was
    If AtomicExchange(mRung, 1) = 0 Then GtkSys.RingGtk
    If AtomicAdd(mHolds, 0) > 0 Then SysWakeAll VarPtr(mTop)
End Sub

' Between True and False the library changes things that belong together: GTK shows nothing of it before all is there. (In between no event of the program may come.
' It is no promise: GTK waits for HOLD_MOST at most, so nothing can go wrong but the one picture.)
Public Sub GtkHold(ByVal IsOn As Boolean)
    Dim b(0 To 1) As LongLong
    If mState <> 2 Then Exit Sub
    If IsOn Then AtomicAdd mHolds, 1: GtkRun AddressOf HoldStarts, VarPtr(b(0)) Else AtomicAdd mHolds, -1
End Sub

Private Function HoldStarts(ByVal B As LongPtr) As Long
    mHeldAt = SysMilliseconds()
End Function

' On GTK's thread, from whatever loop it is in: the calls that wait, in their order. It looks a little longer for the next one, as calls seldom come alone.
Public Sub GtkServe()
    Dim n As Long, i As Long, k As Long, j As Long, t As LongLong
    t = SysMilliseconds()
    Do
        AtomicExchange mRung, 1
        Do
            If mNext = 0 Then TakeAll
            If mNext = 0 Then
                For i = 1 To mSpins
                    If AtomicAdd(mTop, 0) <> 0 Then Exit For
                    For k = 1 To 4: j = j + k: Next
                Next
                If i > mSpins Then
                    If AtomicAdd(mHolds, 0) <= 0 Then Exit Do
                    If SysMilliseconds() - mHeldAt > HOLD_MOST Then Exit Do
                    SysWaitWhile VarPtr(mTop), 0, 2
                End If
                TakeAll
            End If
            If mNext <> 0 Then DoNext: n = n + 1
            ' (a program that calls without a pause: GTK draws in between)
            If n > 0 And (n And 127) = 0 Then If SysMilliseconds() - t > 15 Then GtkSys.RingLater: Exit Sub
        Loop
        AtomicExchange mRung, 0
    Loop Until AtomicAdd(mTop, 0) = 0
End Sub

Private Sub TakeAll()
    Dim p As LongLong, after As LongLong
    p = AtomicExchange(mTop, 0)
    Do While p <> 0
        after = MemLongLong(p)
        MemLongLong(p) = mNext
        mNext = p
        p = after
    Loop
End Sub

Private Sub DoNext()
    Dim p As LongLong, was As LongLong, i As Long, bell As LongLong
    p = mNext
    mNext = MemLongLong(p)
    If MemLong(p + CQ_KIND) = 1 Then
        was = mNow: mNow = 0
        i = ComCall(MemLongLong(p + CQ_WORD), -1, MemLongLong(p + CQ_BLOCK))
        mNow = was
        For i = 1 To MemLongLong(p + CQ_BELL)
            MemFree MemLongLong(p + MemLong(p + CQ_DONE) + 8 * i)
        Next
        SysFree p
        AtomicAdd mSent, -1
        Exit Sub
    End If
    was = mNow: mNow = p
    i = ComCall(MemLongLong(p + CQ_WORD), -1, MemLongLong(p + CQ_BLOCK))
    mNow = was
    CallDone p
End Sub

' (After that the caller may be anywhere.)
Private Sub CallDone(ByVal P As LongLong)
    Dim bell As LongLong
    bell = P + CQ_BELL
    If AtomicExchange(MemLong(P + CQ_DONE), 1) = 2 Then GtkSys.Wakes P + CQ_DONE, MemLongLong(bell)
End Sub

' Which of the Count numbers at Block are texts that U gave: they go along and are freed behind the call. How many.
Private Function TakeTexts(ByVal Block As LongLong, ByVal Count As Long) As Long
    Dim i As Long, n As Long
    MemLong(Block - CQ_SIZE + CQ_DONE) = CQ_SIZE + 8 * Count
    For i = 1 To Count
        If MemLongLong(Block + 8 * i) > 65536 Then
            If TextGoes(MemLongLong(Block + 8 * i)) Then
                n = n + 1
                MemLongLong(Block + 8 * Count + 8 * n) = MemLongLong(Block + 8 * i)
            End If
        End If
    Next
    TakeTexts = n
End Function

' ---------------------------------------------------------------- what GTK tells

' This thread's queue, made by its first form.
Public Function GtkHome() As LongLong
    If mHome <> 0 Then GtkHome = mHome: Exit Function
    GuiStart
    SysLockEnter mFreeLock
    mHome = mFreeHomes
    If mHome <> 0 Then mFreeHomes = MemLongLong(mHome + HQ_NEXT)
    SysLockLeave mFreeLock
    If mHome = 0 Then mHome = SysAlloc(HQ_SIZE)
    If mHome = 0 Then RaiseNumber 7
    MemZero mHome, HQ_SIZE
    MemLongLong(mHome + HQ_WINDOW) = MainWindow
    GtkHome = mHome
End Function

' The last form of this thread is gone: nothing is told to it any more. (GTK's thread has done all that it was sent, as the form's window went by a call that waited.)
Public Sub HomeEnds()
    Dim h As LongLong
    h = mHome
    If h = 0 Then Exit Sub
    PurgeAll
    TextsEnd
    mHome = 0
    SysLockEnter mFreeLock
    MemLongLong(h + HQ_NEXT) = mFreeHomes
    mFreeHomes = h
    SysLockLeave mFreeLock
End Sub

' A new record for Owner, all else 0. 0: no memory.
Public Function NewRecord(ByVal Owner As LongLong, ByVal What As Long) As LongLong
    NewRecord = SysAlloc(RQ_SIZE)
    If NewRecord = 0 Then Exit Function
    MemZero NewRecord, RQ_SIZE
    MemLongLong(NewRecord + RQ_OWNER) = Owner
    MemLongLong(NewRecord + RQ_WHAT) = What
End Function

' On GTK's thread: record R goes to Home. What a call of Home itself brings about is done as soon as the call is over, the rest when its turn comes.
Public Sub TellHome(ByVal Home As LongLong, ByVal R As LongLong)
    If mNow <> 0 Then
        If MemLongLong(mNow + CQ_HOME) = Home Then
            If MemLongLong(mNow + CQ_LAST) = 0 Then MemLongLong(mNow + CQ_TOLD) = R Else MemLongLong(MemLongLong(mNow + CQ_LAST)) = R
            MemLongLong(mNow + CQ_LAST) = R
            Exit Sub
        End If
    End If
    PutRecord Home, R
End Sub

Public Sub PutRecord(ByVal Home As LongLong, ByVal R As LongLong)
    Dim last As LongLong, i As Long, k As LongLong, same As Boolean
    SysLockEnterAt Home
    last = MemLongLong(Home + HQ_LAST)
    If last <> 0 And (MemLong(R + RQ_FLAGS) And RF_LATEST) <> 0 Then
        same = MemLongLong(last + RQ_OWNER) = MemLongLong(R + RQ_OWNER) And MemLongLong(last + RQ_WHAT) = MemLongLong(R + RQ_WHAT) And MemLong(last + RQ_FLAGS) = MemLong(R + RQ_FLAGS) _
            And MemLongLong(last + RQ_HELD) = MemLongLong(R + RQ_HELD)
        If (MemLong(R + RQ_FLAGS) And RF_SAME) <> 0 Then If MemLongLong(last + RQ_C) <> MemLongLong(R + RQ_C) Then same = False
        If same Then
            For i = RQ_A To RQ_TEXT Step 8
                k = MemLongLong(last + i): MemLongLong(last + i) = MemLongLong(R + i): MemLongLong(R + i) = k
            Next
            If (MemLong(R + RQ_FLAGS) And RF_EVENT) <> 0 Then AtomicAdd MemLong(Home + HQ_INPUTS), -1
            SysLockLeaveAt Home
            FreeRecord R
            Exit Sub
        End If
    End If
    If last = 0 Then MemLongLong(Home + HQ_FIRST) = R Else MemLongLong(last) = R
    MemLongLong(Home + HQ_LAST) = R
    SysLockLeaveAt Home
    RingHome Home
End Sub

' ---- events that wait (GtkInput)

Public Sub AddInput(ByVal Home As LongLong)
    AtomicAdd MemLong(Home + HQ_INPUTS), 1
End Sub

Public Function InputWaits(ByVal Home As LongLong) As Boolean
    InputWaits = AtomicAdd(MemLong(Home + HQ_INPUTS), 0) > 0 Or AtomicAdd(MemLong(Home + HQ_WATCH), 0) <> 0
End Function

Public Sub InputWatch(ByVal IsOn As Boolean)
    If mHome <> 0 Then AtomicExchange MemLong(mHome + HQ_WATCH), -CLng(IsOn)
End Sub

Public Sub RingHome(ByVal Home As LongLong)
    If AtomicExchange(MemLong(Home + HQ_RUNG), 1) = 0 Then Win32.PostMessageW MemLongLong(Home + HQ_WINDOW), GTKRING, 0, 0
End Sub

Public Sub FreeRecord(ByVal R As LongLong)
    If MemLongLong(R + RQ_HELD) <> 0 Then g_object_unref MemLongLong(R + RQ_HELD)
    If (MemLong(R + RQ_FLAGS) And RF_EVENT) <> 0 Then gdk_event_unref MemLongLong(R + RQ_A)
    If MemLongLong(R + RQ_TEXT) <> 0 Then SysFree MemLongLong(R + RQ_TEXT)
    SysFree R
End Sub

' The first record of this thread's queue is taken out; 0: there is none.
Private Function NextRecord() As LongLong
    If mHome = 0 Then Exit Function
    SysLockEnterAt mHome
    NextRecord = MemLongLong(mHome + HQ_FIRST)
    If NextRecord <> 0 Then
        MemLongLong(mHome + HQ_FIRST) = MemLongLong(NextRecord)
        If MemLongLong(NextRecord) = 0 Then MemLongLong(mHome + HQ_LAST) = 0
        MemLongLong(NextRecord) = 0
    End If
    SysLockLeaveAt mHome
End Function

Private Function HasRecord() As Boolean
    If mHome = 0 Then Exit Function
    SysLockEnterAt mHome
    HasRecord = MemLongLong(mHome + HQ_FIRST) <> 0
    SysLockLeaveAt mHome
End Function

' GTKRING came to the hidden window of this thread: one record. The next one gets a message of its own, so that the others of the program have their turn.
Public Sub GtkRang()
    Dim r As LongLong
    If mHome = 0 Then Exit Sub
    AtomicExchange MemLong(mHome + HQ_RUNG), 0
    r = NextRecord()
    If r = 0 Then Exit Sub
    If HasRecord() Then RingHome mHome
    DoRecord r
End Sub

Private Sub DoRecord(ByVal R As LongLong)
    If (MemLong(R + RQ_FLAGS) And RF_SOON) <> 0 Then GtkPutOff = GtkPutOff - 1
    GtkTold R
    If (MemLong(R + RQ_FLAGS) And RF_EVENT) <> 0 And mHome <> 0 Then AtomicAdd MemLong(mHome + HQ_INPUTS), -1
    FreeRecord R
End Sub

' What a call of this thread brought about.
Private Sub DoTold(ByVal First As LongLong)
    Dim list(0 To 1) As LongLong, r As LongLong
    list(0) = First: list(1) = mRests
    mRests = VarPtr(list(0))
    Do While list(0) <> 0
        r = list(0)
        list(0) = MemLongLong(r)
        DoRecord r
    Loop
    mRests = list(1)
End Sub

' Owner goes, and GTK has nothing of it any more: nothing that was told comes to it.
Public Sub PurgeFor(ByVal Owner As LongLong)
    Dim p As LongLong
    p = mRests
    Do While p <> 0
        MemLongLong(p) = Sifted(MemLongLong(p), Owner, 0)
        p = MemLongLong(p + 8)
    Loop
    If mHome = 0 Then Exit Sub
    Sift Owner, 0
End Sub

' One that is not done. (Called on the home's thread.)
Private Sub Drops(ByVal R As LongLong)
    If (MemLong(R + RQ_FLAGS) And RF_SOON) <> 0 Then GtkPutOff = GtkPutOff - 1
    If (MemLong(R + RQ_FLAGS) And RF_EVENT) <> 0 Then AtomicAdd MemLong(mHome + HQ_INPUTS), -1
    FreeRecord R
End Sub

Private Sub PurgeAll()
    Dim r As LongLong
    Do
        r = NextRecord()
        If r = 0 Then Exit Do
        Drops r
    Loop
End Sub

Private Sub Sift(ByVal Owner As LongLong, ByVal Number As LongLong)
    Dim list As LongLong, r As LongLong
    SysLockEnterAt mHome
    list = MemLongLong(mHome + HQ_FIRST)
    MemLongLong(mHome + HQ_FIRST) = 0: MemLongLong(mHome + HQ_LAST) = 0
    SysLockLeaveAt mHome
    list = Sifted(list, Owner, Number)
    If list = 0 Then Exit Sub
    ' (back in front of what came since)
    r = list
    Do While MemLongLong(r) <> 0: r = MemLongLong(r): Loop
    SysLockEnterAt mHome
    MemLongLong(r) = MemLongLong(mHome + HQ_FIRST)
    If MemLongLong(r) = 0 Then MemLongLong(mHome + HQ_LAST) = r
    MemLongLong(mHome + HQ_FIRST) = list
    SysLockLeaveAt mHome
End Sub

' The list without the records for Owner, or the one with Number.
Private Function Sifted(ByVal First As LongLong, ByVal Owner As LongLong, ByVal Number As LongLong) As LongLong
    Dim r As LongLong, after As LongLong, last As LongLong, goes As Boolean
    r = First
    Do While r <> 0
        after = MemLongLong(r)
        If Number <> 0 Then goes = MemLongLong(r + RQ_NUMBER) = Number Else goes = MemLongLong(r + RQ_OWNER) = Owner
        If goes Then
            Drops r
        Else
            If last = 0 Then Sifted = r Else MemLongLong(last) = r
            MemLongLong(r) = 0
            last = r
        End If
        r = after
    Loop
End Function

' ---------------------------------------------------------------- later

' Owner gets What once: in the next turn of this thread's loop (0), or after Every milliseconds. The number that TimeEnds takes.
Public Function TimeStart(ByVal Owner As LongLong, ByVal Every As Long, Optional ByVal What As GtkSignals = sgTimer) As Long
    Dim r As LongLong
    r = NewRecord(Owner, What)
    If r = 0 Then RaiseNumber 7
    mNumber = mNumber + 1
    If mNumber > 1000000000 Then mNumber = 1
    MemLongLong(r + RQ_NUMBER) = mNumber
    TimeStart = mNumber
    If Every = 0 Then
        MemLong(r + RQ_FLAGS) = RF_SOON
        GtkPutOff = GtkPutOff + 1
        PutRecord GtkHome(), r
        Exit Function
    End If
    MemLongLong(r) = mTimes
    mTimes = r
    If Win32.SetTimer(MainWindow, TIMES + mNumber, Every, AddressOf OnTime) = 0 Then TimeEnds TimeStart: RaiseNumber 7
End Function

Public Sub TimeEnds(ByVal Number As Long)
    Dim r As LongLong
    If Number = 0 Then Exit Sub
    r = TakeTime(Number)
    If r <> 0 Then FreeRecord r: Exit Sub
    If mHome <> 0 Then Sift 0, Number
End Sub

Private Function TakeTime(ByVal Number As Long) As LongLong
    Dim r As LongLong, last As LongLong
    r = mTimes
    Do While r <> 0
        If MemLongLong(r + RQ_NUMBER) = Number Then
            If last = 0 Then mTimes = MemLongLong(r) Else MemLongLong(last) = MemLongLong(r)
            MemLongLong(r) = 0
            Win32.KillTimer MainWindow, TIMES + Number
            TakeTime = r
            Exit Function
        End If
        last = r
        r = MemLongLong(r)
    Loop
End Function

Private Sub OnTime(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Id As LongPtr, ByVal When As Long)
    Dim r As LongLong
    r = TakeTime(Id - TIMES)
    If r <> 0 Then DoRecord r
End Sub

' What waits to be drawn, before this thread waits for another one (FormData.FormDoor).
Public Sub GtkDrawNow()
    Dim r As LongLong, list As LongLong, last As LongLong
    If GtkPutOff = 0 Or mHome = 0 Then Exit Sub
    SysLockEnterAt mHome
    r = MemLongLong(mHome + HQ_FIRST)
    Do While r <> 0
        list = MemLongLong(r)
        If MemLongLong(r + RQ_WHAT) = sgDraw Then
            If last = 0 Then MemLongLong(mHome + HQ_FIRST) = list Else MemLongLong(last) = list
            If list = 0 Then MemLongLong(mHome + HQ_LAST) = last
            SysLockLeaveAt mHome
            MemLongLong(r) = 0
            DoRecord r
            last = 0
            SysLockEnterAt mHome
            r = MemLongLong(mHome + HQ_FIRST)
        Else
            last = r
            r = list
        End If
    Loop
    SysLockLeaveAt mHome
End Sub

' ---------------------------------------------------------------- until GTK has nothing to do

' DoEvents, and who wants to see what became of a change: GTK does all that it can do now; what it tells is in the queue then. At most 50 ms.
Public Sub GtkSettle()
    Dim p As LongLong
    If mState <> 2 Or OnGtk Then Exit Sub
    p = SysAlloc(16)
    If p = 0 Then Exit Sub
    MemLongLong(p) = 0: MemLongLong(p + 8) = 0
    GtkRun AddressOf AsksIdle, p
    SysWaitWhile p, 0, 50
    If AtomicExchange(MemLong(p), 2) = 1 Then SysFree p
End Sub

Private Function AsksIdle(ByVal P As LongPtr) As Long
    Dim id As Long
    id = g_idle_add_full(300, AddressOf OnIdle, P, 0)         ' (behind all that GTK and GDK do)
End Function

Private Function OnIdle(ByVal P As LongPtr) As Long
    If AtomicExchange(MemLong(P), 1) = 2 Then SysFree P Else SysWakeAll P
End Function

' All records of this thread that are there now, for loops of the library that take no message.
Public Sub GtkDoAll()
    Dim r As LongLong, n As Long
    For n = 1 To 1000
        r = NextRecord()
        If r = 0 Then Exit For
        DoRecord r
    Next
End Sub

' ---------------------------------------------------------------- the start and the end

' Error 53: GTK is not there; 453: it is too old; 5: there is no screen.
Public Sub GtkStart()
    Dim s As Long
    Do
        s = AtomicCompareExchange(mState, 1, 0)
        If s >= 2 Then Exit Sub
        If s = 0 Then Exit Do
        SysWaitWhile VarPtr(mState), 1, -1
    Loop
    mSpins = IIf(SysProcessorCount() > 1, SPINS, 0)
    mFailed = 0
    GtkAtEnd = AddressOf GtkEnds
    mHandle = SysThreadCreate(AddressOf GtkMain, 0)
    If mHandle = 0 Then AtomicExchange mState, 0: SysWakeAll VarPtr(mState): RaiseNumber 7
    SysWaitWhile VarPtr(mState), 1, -1
    If AtomicAdd(mState, 0) = 2 Then Exit Sub
    SysThreadWait mHandle
    SysThreadClose mHandle
    AtomicExchange mState, 0
    SysWakeAll VarPtr(mState)
    Err.Raise mFailed, , mFailedText
End Sub

' GTK's thread.
Private Function GtkMain(ByVal Nothing_ As LongPtr) As LongPtr
    Dim k As Long
    mBlock = ThreadBlock
    If Not Begins() Then
        mBlock = 0
        AtomicExchange mState, 4
        SysWakeAll VarPtr(mState)
        Exit Function
    End If
    AtomicExchange mState, 2
    SysWakeAll VarPtr(mState)
    Do While mQuits = 0
        k = g_main_context_iteration(0, 1)
    Loop
    AtomicExchange mState, 3
    SysWakeAll VarPtr(mState)
End Function

Private Function Begins() As Boolean
    On Error GoTo failed
    GtkSys.BeforeStart
    gdk_set_allowed_backends U(GtkSys.GtkBackend())
    If gtk_init_check() = 0 Then Err.Raise 5, , "GTK 4 finds no screen"
    If g_main_context_acquire(0) = 0 Then Err.Raise 5, , "GTK's work belongs to another thread"
    GtkSys.ServeStart
    GtkPrepare
    Begins = True
    Exit Function
failed:
    mFailed = Err.Number
    mFailedText = Err.Description
End Function

Private Function Quits(ByVal Nothing_ As LongPtr) As Long
    mQuits = 1
End Function

' Runtime.EndProgram: GTK's thread ends before the system takes the process apart. It does so at once; that it does not within 2 s is a fault, and is said.
Public Function GtkEnds(ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim ends As LongLong, q As LongLong, k As Long
    If mState <> 2 Or OnGtk Then Exit Function
    ends = SysMilliseconds() + 2000
    ' (not by GtkCross: nothing that is told is done any more)
    q = SysAlloc(CQ_SIZE)
    If q = 0 Then Exit Function
    MemZero q, CQ_SIZE
    MemLongLong(q + CQ_WORD) = AddressOf Quits
    Push q
    Do While Not SysThreadDone(mHandle)
        If SysMilliseconds() > ends Then SysWriteErr "UBE: GTK's thread did not end within 2 s" & SysLineEnd(): Exit Do
        k = 0
        SysWaitWhile VarPtr(k), 0, 1
    Loop
End Function

' A Double in plain memory (a block's, a record's, an event's).
Public Property Get DoubleAt(ByVal P As LongLong) As Double
    MemLongLong(VarPtr(DoubleAt)) = MemLongLong(P)
End Property

Public Property Let DoubleAt(ByVal P As LongLong, ByVal Value As Double)
    MemLongLong(P) = MemLongLong(VarPtr(Value))
End Property
