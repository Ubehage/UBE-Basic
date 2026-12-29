VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Mutex"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A lock that one thread at a time can hold (vb6-lang/03-threads.md "Mutex"). It is the lock every object has: SyncLock on a Mutex
' takes the same one as Enter.
Option Explicit

' Waits until no other thread holds it. The thread that holds it may enter again, and must leave as often.
Public Sub Enter()
    Dim ok As Boolean
    ok = ObjLockEnter(ObjPtr(Me), -1)
End Sub

' The same, but gives False when Milliseconds ran out first (none: it does not wait; -1: no limit).
Public Function TryEnter(Optional ByVal Milliseconds As Long = 0) As Boolean
    If Milliseconds < -1 Then RaiseNumber 5
    TryEnter = ObjLockEnter(ObjPtr(Me), Milliseconds)
End Function

' Error 5 when this thread does not hold it.
Public Sub Leave()
    If Not ObjLockLeave(ObjPtr(Me)) Then RaiseNumber 5
End Sub
