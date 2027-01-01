Attribute VB_Name = "SysHere"
' Windows' part of ServeThreads: what tells a library that a thread of its host leaves COM or ends. Measured: COM calls an IInitializeSpy just before the
' thread leaves, when everything of COM still works; a thread's slot (Runtime.ForeignEnd) comes later, outside the loader's lock too, but at the
' process's end inside it, with the other threads gone.
Option Explicit

Private Declare Function CoRegisterInitializeSpy Lib "ole32" (ByVal pSpy As LongPtr, ByVal puliCookie As LongPtr) As Long
Private Declare Function CoRevokeInitializeSpy Lib "ole32" (ByVal uliCookie As LongLong) As Long
Private Declare Function CoGetApartmentType Lib "ole32" (ByVal pAptType As LongPtr, ByVal pAptQualifier As LongPtr) As Long
Private Declare Function RtlDllShutdownInProgress Lib "ntdll" () As Byte

Private Const E_NOINTERFACE As Long = &H80004002
Private Const IID_TAIL As LongLong = &H46000000000000C0^

Private Table(0 To 6) As LongLong
Private This1(0 To 0) As LongLong
Private PerFormThread mCookie As LongLong      ' by which COM knows this thread's spy
Private PerFormThread mSpies As Long           ' 1: it has one

' COM is to tell when this thread leaves it, or no longer. (Only for a thread with an apartment of its own: that ends then, with all objects in it. The one that
' many threads share stays, whoever leaves it: of such a thread only its own end counts.)
Public Sub HereTellEnd(ByVal Wanted As Boolean)
    Dim kind As Long, how As Long
    If Wanted Then
        If CoGetApartmentType(VarPtr(kind), VarPtr(how)) <> 0 Then Exit Sub
        If kind <> 0 And kind <> 3 Then Exit Sub        ' APTTYPE_STA, APTTYPE_MAINSTA
        Table(0) = AddressOf SpyQuery: Table(1) = AddressOf SpyCount: Table(2) = AddressOf SpyCount
        Table(3) = AddressOf SpyBefore: Table(4) = AddressOf SpyAfter: Table(5) = AddressOf SpyLeaves: Table(6) = AddressOf SpyLeft
        This1(0) = VarPtr(Table(0))
        If CoRegisterInitializeSpy(VarPtr(This1(0)), VarPtr(mCookie)) = 0 Then mSpies = 1
    ElseIf mSpies <> 0 Then
        mSpies = 0
        kind = CoRevokeInitializeSpy(mCookie)
    End If
End Sub

' The thread ends: code of the program may still run, unless the whole process ends.
Public Function HereMayEnd() As Boolean
    HereMayEnd = (RtlDllShutdownInProgress() = 0)
End Function

' Whether the end of the process is a time for that: no, its first thread has left COM before.
Public Function HereEndsLate() As Boolean
End Function

Public Function SpyQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = This
    ' (IUnknown, IInitializeSpy)
    If MemLongLong(Iid) = 0 And MemLongLong(Iid + 8) = IID_TAIL Then Exit Function
    If MemLong(Iid) = &H34 And MemLongLong(Iid + 8) = IID_TAIL Then Exit Function
    MemLongLong(Out) = 0
    SpyQuery = E_NOINTERFACE
End Function

Public Function SpyCount(ByVal This As LongLong) As Long
    SpyCount = 2
End Function

Public Function SpyBefore(ByVal This As LongLong, ByVal Kind As Long, ByVal Count As Long) As Long
End Function

Public Function SpyAfter(ByVal This As LongLong, ByVal Result As Long, ByVal Kind As Long, ByVal Count As Long) As Long
    SpyAfter = Result
End Function

' Count: how often the thread has entered COM and not left it.
Public Function SpyLeaves(ByVal This As LongLong, ByVal Count As Long) As Long
    If Count = 1 Then SpyLeaves = HereTold(0, 2, 0)
End Function

Public Function SpyLeft(ByVal This As LongLong, ByVal Count As Long) As Long
End Function
