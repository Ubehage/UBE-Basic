VERSION 5.00
Begin VB.Form FOver 
   Caption         =   "Over"
   ClientHeight    =   1200
   ClientLeft      =   300
   ClientTop       =   900
   ClientWidth     =   3300
   StartUpPosition =   0  'Manual
   Begin VB.Timer tmrTick 
      Interval        =   50
      Left            =   120
      Top             =   120
   End
   Begin VB.Menu mnuAll 
      Caption         =   "&All"
      Begin VB.Menu mnuOne 
         Caption         =   "&One"
      End
      Begin VB.Menu mnuTwo 
         Caption         =   "&Two"
      End
   End
End
Attribute VB_Name = "FOver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public No As Long, Ticks As Long

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Note "form " & No & " is asked, mode " & UnloadMode
    Check gThread(No) = App.ThreadID, "form " & No & " is asked on its own thread"
    AtomicAdd gAsked, 1
    If gRefuse <> 0 And No = 3 Then Cancel = True
End Sub

Private Sub tmrTick_Timer()
    Ticks = Ticks + 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Note "form " & No & " is unloaded"
    If gWay = "slow" Then Nap 300 * No
    If gWay = "print" Then Printer.Print "form " & No: Printer.EndDoc
    If gWay = "unloadbox" And No = 2 Then CallNew ClosesBox(): MsgBox "Form 2 says goodbye."
    If gWay = "lock" Then
        SyncLock gGate
            Nap 20
        End SyncLock
    End If
    Note "form " & No & " is done"
    UnloadDone
End Sub
