VERSION 5.00
Begin VB.Form FMain
   Caption = "P20 loaded by a worker"
   ClientWidth = 4500
   ClientHeight = 1800
   StartUpPosition = 2
   Begin VB.CommandButton cmdA
      Left = 120
      Top = 120
      Width = 1500
      Height = 450
      TabIndex = 0
      Caption = "Hit"
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub Form_Load()
    AtomicExchange LoadID, App.ThreadID
End Sub
Private Sub cmdA_Click()
    AtomicExchange ClickID, App.ThreadID: AtomicAdd Clicks, 1
End Sub
