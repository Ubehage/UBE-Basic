Attribute VB_Name = "Module1"
'LockEnter is the library's own (T43): a program without a procedure of that name has none.
Option Explicit

Function Main() As Long
  Dim L As Long
  LockEnter VarPtr(L)
End Function
