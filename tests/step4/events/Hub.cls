VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hub"
Option Explicit
' The source that every thread of EvThreads raises through.

Public Event Tick(ByVal From As Long, Count As Long)

Public Sub Fire(ByVal From As Long)
    Dim n As Long
    RaiseEvent Tick(From, n)
End Sub
