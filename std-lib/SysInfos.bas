Attribute VB_Name = "SysInfos"
' The SysInfo objects that get events, and how a notice of the system reaches them (vb6-lang/26-system-events.md). SysEvents (win-lib, lin-lib)
' asks the system for the notices and calls Announce, on the thread that made the objects.
Option Explicit

Public Enum SystemNotice
    TellPowerQuerySuspend
    TellPowerSuspend
    TellPowerResume
    TellPowerStatus
    TellDisplay
    TellSysColors
    TellSetting
    TellTime
    TellDevMode
    TellDeviceArrival
    TellDeviceQueryRemove
    TellDeviceQueryRemoveFailed
    TellDeviceRemovePending
    TellDeviceRemoveComplete
    TellDeviceOther
    TellQueryConfig
    TellConfigChanged
    TellConfigCancelled
    TellClipboard
    TellTheme
    TellFonts
    TellLocale
    TellKeyboardLayout
    TellSessionLocked
    TellSessionUnlocked
    TellSessionConnected
    TellSessionDisconnected
    TellSessionEnding
    TellActivated
    TellDeactivated
    TellMonitorPower
    TellLowMemory
    TellNetwork
    TellCompositor
    TellHotKey
End Enum

' The list: a node for each object, in the order they were made
Private Const NODE_THREAD As Long = 8         ' mMe of its thread (at 0: its address)
Private Const NODE_SERIAL As Long = 16
Private Const NODE_WAKE As Long = 24          ' what WatchStart gave there; 0: that thread has ended
Private Const NODE_NEXT As Long = 32
Private mLock As LongLong
Private mFirst As LongLong
Private mLast As LongLong
Private mSerial As LongLong

Private PerThread mMe As LongLong             ' a number that no other thread has or had; 0 before the first object
Private PerThread mWake As LongLong           ' what WatchStart gave, 0 while nothing is watched
Private PerThread mDepth As Long              ' how many Announce run
Private PerThread mLeft As Boolean            ' objects went away meanwhile

' A SysInfo is made on this thread: its events will come here.
Public Sub SysInfoJoin(ByVal Address As LongLong)
    Dim p As LongLong
    p = MemAlloc(40)
    If mWake = 0 Then mWake = WatchStart()
    SysLockEnter mLock
    mSerial = mSerial + 1
    If mMe = 0 Then mMe = mSerial
    MemLongLong(p) = Address
    MemLongLong(p + NODE_THREAD) = mMe
    MemLongLong(p + NODE_SERIAL) = mSerial
    MemLongLong(p + NODE_WAKE) = mWake
    If mFirst = 0 Then mFirst = p Else MemLongLong(mLast + NODE_NEXT) = p
    mLast = p
    SysLockLeave mLock
End Sub

' It is destroyed, on any thread. With the last one of a thread the watching ends there.
Public Sub SysInfoLeave(ByVal Address As LongLong)
    Dim p As LongLong, before As LongLong, thread As LongLong
    SysLockEnter mLock
    p = mFirst
    Do Until p = 0
        If MemLongLong(p) = Address Then Exit Do
        before = p
        p = MemLongLong(p + NODE_NEXT)
    Loop
    If p = 0 Then SysLockLeave mLock: Exit Sub
    If before = 0 Then mFirst = MemLongLong(p + NODE_NEXT) Else MemLongLong(before + NODE_NEXT) = MemLongLong(p + NODE_NEXT)
    If p = mLast Then mLast = before
    thread = MemLongLong(p + NODE_THREAD)
    If thread <> mMe And MemLongLong(p + NODE_WAKE) <> 0 Then If Not HasInfos(thread) Then WatchWake MemLongLong(p + NODE_WAKE)
    SysLockLeave mLock
    MemFree p
    If thread <> mMe Then Exit Sub
    mLeft = True
    If mDepth = 0 Then StopIfIdle
End Sub

' (inside mLock)
Private Function HasInfos(ByVal Thread As LongLong) As Boolean
    Dim p As LongLong
    p = mFirst
    Do Until p = 0
        If MemLongLong(p + NODE_THREAD) = Thread Then HasInfos = True: Exit Function
        p = MemLongLong(p + NODE_NEXT)
    Loop
End Function

' Objects of this thread went away: also what WatchWake brings about.
Public Sub StopIfIdle()
    Dim some As Boolean
    If mDepth > 0 Then mLeft = True: Exit Sub
    mLeft = False
    SysLockEnter mLock
    some = HasInfos(mMe)
    SysLockLeave mLock
    If some Or mWake = 0 Then Exit Sub
    mWake = 0
    WatchStop
End Sub

' The watching of the thread with this number ends: nobody may wake it any more.
Public Sub WatchGone(ByVal Wake As LongLong)
    Dim p As LongLong
    SysLockEnter mLock
    p = mFirst
    Do Until p = 0
        If MemLongLong(p + NODE_WAKE) = Wake Then MemLongLong(p + NODE_WAKE) = 0
        p = MemLongLong(p + NODE_NEXT)
    Loop
    SysLockLeave mLock
End Sub

' Something happened: every object of this thread that exists now is told, in the order they were made. A, B, Data and Name are the event's
' arguments (SysInfo.Happens).
Public Sub Announce(ByVal What As SystemNotice, Optional ByVal A As Long, Optional ByVal B As Long, Optional ByVal Data As LongLong, _
    Optional ByVal Name As String, Optional ByRef Cancel As Boolean)
    Dim s As SysInfo, done As LongLong, last As LongLong
    mDepth = mDepth + 1
    SysLockEnter mLock
    last = mSerial
    SysLockLeave mLock
    Do
        Set s = NextInfo(done, last)
        If s Is Nothing Then Exit Do
        s.Happens What, A, B, Data, Name, Cancel
    Loop
    mDepth = mDepth - 1
    If mDepth = 0 And mLeft Then StopIfIdle
End Sub

' This thread's next object after number Done, up to number Last; one that is being destroyed is passed over.
Private Function NextInfo(ByRef Done As LongLong, ByVal Last As LongLong) As SysInfo
    Dim p As LongLong, s As SysInfo
    SysLockEnter mLock
    p = mFirst
    Do Until p = 0
        If MemLongLong(p + NODE_SERIAL) > Last Then Exit Do
        If MemLongLong(p + NODE_THREAD) = mMe And MemLongLong(p + NODE_SERIAL) > Done Then
            Done = MemLongLong(p + NODE_SERIAL)
            If Runtime.ObjTryAddRef(MemLongLong(p)) Then MemLongLong(VarPtr(s)) = MemLongLong(p): Exit Do
        End If
        p = MemLongLong(p + NODE_NEXT)
    Loop
    SysLockLeave mLock
    Set NextInfo = s
End Function
