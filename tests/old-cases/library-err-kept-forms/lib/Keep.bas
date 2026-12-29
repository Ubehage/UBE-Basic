Attribute VB_Name = "Keep"
'A test library: library procedures that must keep their caller's Err when they succeed or recover (0.0.302):
'one whose only On Error is GoTo 0 or GoTo -1, Resume-Next-always ones that read no Err (their own errors are dropped,
'DropUnreadErrors) with their own error, a callee's, Err.Raise and a mix, one that reads Err after an On Error that
'comes after other statements, and a class whose Class_Terminate has its own error.
Option Explicit

'What Keeper's Class_Terminate read: its own error's number.
Public KeeperSeen As Long

'Raises error N.
Private Function Fails(ByVal N As Long) As Long
  Err.Raise N
End Function

'Only On Error GoTo 0, success: 1.
Public Function KeepGoToZeroOnly() As Long
  On Error GoTo 0
  KeepGoToZeroOnly = 1
End Function

'Only On Error GoTo -1, success: 2.
Public Function KeepGoToMinusOnly() As Long
  On Error GoTo -1
  KeepGoToMinusOnly = 2
End Function

'Resume Next always on, its own error (division by zero), reads no Err: 3.
Public Function KeepDropOwn(ByVal Zero As Long) As Long
  On Error Resume Next
  KeepDropOwn = (1 \ Zero)
  KeepDropOwn = 3
End Function

'Resume Next always on, a callee's error, reads no Err: 4.
Public Function KeepDropCallee() As Long
  On Error Resume Next
  KeepDropCallee = Fails(9)
  KeepDropCallee = 4
End Function

'Resume Next always on, its own Err.Raise, reads no Err: 5.
Public Function KeepDropRaise() As Long
  On Error Resume Next
  Err.Raise 17
  KeepDropRaise = 5
End Function

'Resume Next always on, a callee's error, then its own, then Err.Raise, reads no Err: 6.
Public Function KeepDropMix(ByVal Zero As Long) As Long
  On Error Resume Next
  KeepDropMix = Fails(9)
  KeepDropMix = (1 \ Zero)
  Err.Raise 18
  KeepDropMix = 6
End Function

'A handler; a callee that recovers by Resume Next always (its errors dropped), then a read: 700 (VB6 code reads 0
'after its own On Error, and the callee keeps that).
Public Function KeepReadAfterDropped() As Long
  On Error GoTo Failed
  KeepReadAfterDropped = KeepDropMix(0)
  KeepReadAfterDropped = (700 + Err.Number)
  Exit Function
Failed:
  KeepReadAfterDropped = -7
End Function

'Statements before its On Error (no label or GoTo before it), then a read before any error: 800.
Public Function KeepLateReadFirst() As Long
  Dim Count As Long

  Count = 1
  If (Count = 1) Then Count = 2
  On Error Resume Next
  KeepLateReadFirst = (798 + Count + Err.Number)
End Function

'Statements before its On Error, then a read after a callee's error: 900 + 9 = 909.
Public Function KeepLateReadAfter() As Long
  Dim Count As Long

  For Count = 1 To 3
    KeepLateReadAfter = Count
  Next Count
  On Error GoTo Failed
  KeepLateReadAfter = Fails(9)
  Exit Function
Failed:
  KeepLateReadAfter = (900 + Err.Number)
End Function
