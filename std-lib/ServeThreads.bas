Attribute VB_Name = "ServeThreads"
' A library (ActiveX DLL or control) where each thread that uses it has its own copy of the module variables and its own forms (all but those with ThreadingModel=0;
' compiler/DESIGN.md "Libraries and threads"). Sub Main runs on each thread before other code of the library does. When the thread leaves COM or ends,
' its forms are closed and its variables freed. What tells of that is the system's part (SysHere).
Option Explicit

Private PerFormThread mNow As Long             ' 1: this thread uses the library and will tell when it ends
Private PerFormThread mMain As Long            ' of Sub Main on this thread: 0 not run, 1 it runs, 2 done
Private mCount As LongLong                 ' how many such threads there are
Private mMaker As LongLong                 ' SysServe.Maker
Public ServeThread As LongLong             ' HereTold, once the library is ready: Runtime tells it that a thread comes (0) or ends (1)

Public Sub HereReady(ByVal Maker As LongLong)
    mMaker = Maker
    ServeThread = AddressOf HereTold
End Sub

' (ServeThread) What 0: a thread calls the library that never did before; 1: it ends (with the whole process: ServeThread is 0 then); 2: it leaves COM (SysHere).
Public Function HereTold(ByVal Block As LongLong, ByVal What As LongLong, ByVal B As LongLong) As Long
    Dim hr As Long
    On Error Resume Next
    If What = 0 Then
        hr = HereBegin(mMaker)
    ElseIf What = 2 Or HereMayEnd() Then
        HereEnd
    Else
        ServeThread = 0
    End If
End Function

' This thread is about to run code of the library: Sub Main comes first. The result is the error of that.
Public Function HereBegin(ByVal Maker As LongLong) As Long
    If mNow = 0 Then
        mNow = 1
        AtomicAdd mCount, 1
        HereTellEnd True
    End If
    If mMain <> 0 Then Exit Function
    mMain = 1
    HereBegin = ComCall(Maker, -1, -1, 0)
    mMain = IIf(HereBegin < 0, 0, 2)
End Function

' No other thread has variables of the library. Then it may leave memory, and this one will not tell of its end.
Public Function HereAlone() As Boolean
    If AtomicAdd(mCount, 0) > mNow Then Exit Function
    HereLeaves
    HereAlone = True
End Function

' This thread will not tell of its end.
Private Sub HereLeaves()
    If mNow = 0 Then Exit Sub
    HereTellEnd False
    mNow = 0
    AtomicAdd mCount, -1
End Sub

' It uses the library no more: its forms are closed (nobody is asked), and its variables are freed, objects first. When it comes back all begins anew.
Public Sub HereEnd()
    Dim k As Long
    On Error Resume Next
    If mMain <> 0 Then
        If FormLoop <> 0 Then k = ComCall(FormLoop, -1, -3, 0, 0)
        If ProjectCarried Then CarryLeave
        ThreadVarsNew
        If GuiAtEnd <> 0 Then k = ComCall(GuiAtEnd, -1, 0, 0)
        mMain = 0
    End If
    HereLeaves
End Sub
