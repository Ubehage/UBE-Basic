Attribute VB_Name = "Module1"
'LockEnter and LockLeave are the library's own (T43): a program's procedures of those names are its own.
Option Explicit

Private Count As Long

Sub LockEnter(ByVal Place As LongPtr)
  Count = Count + 1
End Sub

Sub LockLeave(ByVal Place As LongPtr)
  Count = Count + 10
End Sub

Function Main() As Long
  Dim L As Long
  LockEnter VarPtr(L)
  LockLeave VarPtr(L)
  LockEnter VarPtr(L)
  Main = Count + L
End Function
