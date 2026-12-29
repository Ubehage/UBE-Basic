VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Probe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Made As Long
Public Big As String
Private Sub Class_Initialize()
    Made = App.ThreadID
    Big = Space$(50000)
End Sub
Private Sub Class_Terminate()
    Dim n As Long
    If Made <> App.ThreadID Then n = AtomicAdd(WrongThread, 1)
    If PtName <> "" Then n = AtomicAdd(NotEmpty, 1)
    SyncLock Me
        n = AtomicAdd(Ended, 1)
    End SyncLock
End Sub
