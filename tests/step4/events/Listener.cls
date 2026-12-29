VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Listener"
Option Explicit
' A listener of EvThreads: counts the events it gets and the events from its own thread.

Private WithEvents H As Hub
Public Own As Long
Public Got As Long
Public Mine As Long

Public Sub Hook(ByVal X As Hub)
    Set H = X
End Sub

Public Sub Unhook()
    Set H = Nothing
End Sub

Private Sub H_Tick(ByVal From As Long, Count As Long)
    Dim k As Long
    k = AtomicAdd(Got, 1)
    If From = Own Then k = AtomicAdd(Mine, 1)
End Sub

Private Sub Class_Terminate()
    Dim k As Long
    k = AtomicAdd(Ended, 1)
End Sub
