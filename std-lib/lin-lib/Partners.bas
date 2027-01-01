Attribute VB_Name = "Partners"
' A program and the components that it uses have each a connection to the X server and timers of their own, but a thread waits in one of them
' only. (On Windows all share the thread's message queue.) They keep a list together, so that whichever waits serves the others too.
' The list is at mShare: +0 its lock, +8 the first entry. An entry, for one thread of one of them: +0 the next one, +8 the thread, 0: it is free,
' +16 what is asked of it: XEvents.Turn. Entries stay in memory.
Option Explicit

Public PerThread OwnerThere As LongLong      ' the active window of another one, when a window that all wait for is about to be shown
Private mShare As LongLong
Private PerThread mMine As LongLong

' The list, for a component that this one loads (OleAut.OleOpen).
Public Function ShareList() As LongLong
    Dim p As LongLong
    If AtomicAdd(mShare, 0) = 0 Then
        p = SysAlloc(16)
        If p = 0 Then RaiseNumber 7
        If AtomicCompareExchange(mShare, p, 0) <> 0 Then SysFree p
    End If
    PartnersProc = AddressOf PartnersTurn
    OthersAtModal = AddressOf PartnersHold
    ShareList = mShare
End Function

' This component is loaded by one with the list List; the list that it uses.
Public Function ShareWith(ByVal List As LongLong) As LongLong
    Dim was As LongLong
    was = AtomicCompareExchange(mShare, List, 0)
    ShareWith = ShareList()
End Function

' The component that was loaded has the list List already: this one takes it too when nobody is in its own.
Public Sub ShareTheirs(ByVal List As LongLong)
    If List <> mShare Then If MemLongLong(mShare + 8) = 0 Then mShare = List
End Sub

' The thread has a connection from now on, which Proc serves.
Public Sub JoinPartners(ByVal Proc As LongLong)
    Dim p As LongLong, share As LongLong
    share = ShareList()
    SysLockEnterAt share
    p = MemLongLong(share + 8)
    Do While p <> 0
        If MemLongLong(p + 8) = 0 Then Exit Do
        p = MemLongLong(p)
    Loop
    If p = 0 Then
        p = SysAlloc(24)
        If p <> 0 Then MemLongLong(p) = MemLongLong(share + 8): MemLongLong(share + 8) = p
    End If
    If p <> 0 Then
        MemLongLong(p + 16) = Proc
        MemLongLong(p + 8) = SysThreadId()
    End If
    SysLockLeaveAt share
    mMine = p
End Sub

' The thread's connection goes.
Public Sub LeavePartners()
    If mMine <> 0 Then MemLongLong(mMine + 8) = 0
    mMine = 0
End Sub

' The next one after P (0: the first) that this thread also has, 0: there is none.
Public Function NextPartner(ByVal P As LongLong) As LongLong
    Dim t As LongLong
    If P = 0 Then
        If mShare = 0 Then Exit Function
        P = mShare + 8
    End If
    t = SysThreadId()
    Do
        P = MemLongLong(P)
        If P = 0 Then Exit Function
        If MemLongLong(P + 8) = t And P <> mMine Then NextPartner = P: Exit Function
    Loop
End Function

Public Function AskPartner(ByVal P As LongLong, ByVal What As Long, ByVal Place As LongLong) As Long
    AskPartner = ComCall(MemLongLong(P + 16), -1, What, Place)
End Function

' The others do what waits for them. (Runtime.FilesAtEnd tells how it is called.)
Public Function PartnersTurn(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim p As LongLong, rc As Long
    p = NextPartner(0)
    Do While p <> 0
        rc = AskPartner(p, 0, 0)
        p = NextPartner(p)
    Loop
End Function

' A window that all wait for is about to be shown (A = 1) or has gone (2): the windows of the others cannot be used meanwhile.
Public Function PartnersHold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim p As LongLong, rc As Long
    OwnerThere = 0
    p = NextPartner(0)
    Do While p <> 0
        If A = 1 And OwnerThere = 0 Then rc = AskPartner(p, 4, VarPtr(OwnerThere))
        rc = AskPartner(p, A + 1, 0)
        p = NextPartner(p)
    Loop
End Function

' A second one of this component, which is served beside its own connection: GTK (gtk-lib/GtkSysLin.bas).
Public Sub JoinGuest(ByVal Proc As LongLong)
    Dim own As LongLong
    own = mMine
    JoinPartners Proc
    mMine = own
End Sub

Public Function OwnPartner() As LongLong
    OwnPartner = mMine
End Function
