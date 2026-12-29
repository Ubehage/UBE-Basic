VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Thread"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What CallNew gives (vb6-lang/03-threads.md "Thread"): wait for the thread, see whether it still runs,
' its id, what its Function gave. An error that ended the thread is raised by the first Wait. It cannot be
' made with New. Its state is a record std-lib's Runtime shares with the running thread.
Option Explicit

Private mRec As LongLong

Friend Sub Attach(ByVal Rec As LongLong)
    mRec = Rec
End Sub

' True when the thread has ended, False when Milliseconds ran out first. Without Milliseconds (or with
' -1) it waits until the thread has ended.
Public Function Wait(Optional ByVal Milliseconds As Long = -1) As Boolean
    Wait = ThreadRecWait(mRec, Milliseconds)
End Function

Public Property Get Running() As Boolean
    Running = ThreadRecRunning(mRec)
End Property

' What the thread's Function gave; Empty for a Sub, while the thread runs and when an error ended it.
Public Property Get Result() As Variant
    ThreadRecResult mRec, VarPtr(Result)
End Property

' The thread's id, as the system numbers threads.
Public Property Get ID() As Long
    ID = ThreadRecId(mRec)
End Property

' The end of the program does not wait for it.
Friend Sub LetGo()
    ThreadLetGo mRec
End Sub

Private Sub Class_Terminate()
    If mRec <> 0 Then ThreadRecRelease mRec     ' 0: ThreadStart failed before the record was made
End Sub
