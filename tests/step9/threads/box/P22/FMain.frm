VERSION 5.00
Begin VB.Form FMain
   Caption = "P22 events of a class"
   ClientWidth = 4500
   ClientHeight = 1500
   StartUpPosition = 2
   Begin VB.Label lblA
      Left = 120
      Top = 120
      Width = 4000
      Height = 300
      TabIndex = 0
      Caption = "-"
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Public WithEvents C As Clock1
Private Sub C_Beat(ByVal N As Long)
    AtomicAdd Beats, 1
    AtomicExchange BeatID, App.ThreadID
    lblA.Caption = N
End Sub
