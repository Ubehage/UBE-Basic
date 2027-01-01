VERSION 5.00
Begin VB.Form FMain
   Caption = "P14 locks"
   ClientWidth = 4500
   ClientHeight = 2400
   StartUpPosition = 2
   Begin VB.TextBox txtA
      Left = 120
      Top = 120
      Width = 4000
      Height = 330
      TabIndex = 0
      Text = ""
   End
   Begin VB.CommandButton cmdGo
      Left = 120
      Top = 600
      Width = 1500
      Height = 450
      TabIndex = 1
      Caption = "Wait here"
   End
   Begin VB.Label lblA
      Left = 120
      Top = 1200
      Width = 4000
      Height = 300
      TabIndex = 2
      Caption = "-"
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub txtA_Change()
    SyncLock Gate
        InGate = InGate + 1
    End SyncLock
End Sub
Private Sub cmdGo_Click()
    ' the forms' thread waits in every way, for threads that use the form
    Dim J As Thread, K(1 To 4) As Thread, i As Long
    Stage "wait"
    Set J = CallNew UseForm(50): J.Wait: CheckIs J.Result, 50, "Wait in an event"
    Stage "enter"
    For i = 1 To 4: Set K(i) = CallNew Holder(20): Next i
    For i = 1 To 20
        Gate.Enter: lblA.Caption = "enter " & i: Gate.Leave
        SyncLock Gate: lblA.Caption = "sync " & i: End SyncLock
        If Gate.TryEnter(200) Then Gate.Leave
        DoEvents
    Next i
    For i = 1 To 4: K(i).Wait: Next i
    Stage "wait with a lock"
    Set J = CallNew UseForm(30)
    SyncLock Gate                           ' UseForm does not need this lock: no deadlock
        J.Wait
    End SyncLock
    AtomicAdd Rounds, 1
End Sub
