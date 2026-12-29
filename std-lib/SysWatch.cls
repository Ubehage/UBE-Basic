VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SysWatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What SysEvents asked the system for on one thread, and how each of it ends: at the thread's last SysInfo, or with the thread.
Option Explicit

Public Wake As LongLong            ' what WatchStart gave
Private mUndo() As LongLong        ' a procedure and what it gets, two for each
Private mCount As Long

' Proc, a Function that gives 0 (ObjDefault calls it), will get What at the end; what was asked for last ends first.
Public Sub AtEnd(ByVal Proc As LongLong, ByVal What As LongLong)
    ReDim Preserve mUndo(0 To mCount + 1)
    mUndo(mCount) = Proc: mUndo(mCount + 1) = What
    mCount = mCount + 2
End Sub

' It ends before the others.
Public Sub EndNow(ByVal Proc As LongLong, ByVal What As LongLong)
    Dim i As Long, k As Long
    For i = 0 To mCount - 2 Step 2
        If mUndo(i) = Proc And mUndo(i + 1) = What Then
            mCount = mCount - 2
            For k = i To mCount - 1
                mUndo(k) = mUndo(k + 2)
            Next
            ObjDefault Proc, What, 0
            Exit Sub
        End If
    Next
End Sub

Private Sub Class_Terminate()
    Dim i As Long
    SysInfos.WatchGone Wake
    For i = mCount - 2 To 0 Step -2
        ObjDefault mUndo(i), mUndo(i + 1), 0
    Next
End Sub
