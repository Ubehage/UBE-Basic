VERSION 5.00
Begin VB.Form FSub
   Caption = "P17 sub"
   ClientWidth = 3600
   ClientHeight = 1500
   StartUpPosition = 0
   ClientLeft = 5000
   ClientTop = 2000
   Begin VB.TextBox txtA
      Left = 120
      Top = 120
      Width = 3000
      Height = 330
      TabIndex = 0
      Text = "start"
   End
   Begin VB.CommandButton cmdA
      Left = 120
      Top = 600
      Width = 1500
      Height = 450
      TabIndex = 1
      Caption = "Busy"
   End
End
Attribute VB_Name = "FSub"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub Form_Load()
    AtomicAdd Loads, 1: txtA.Text = "loaded"
    Check App.ThreadID = HomeOf, "Load on the loading thread"
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    CheckIs UnloadMode, 1, "UnloadMode"
    If AtomicAdd(Refuse, 0) = 1 Then Cancel = True
End Sub
Private Sub Form_Unload(Cancel As Integer)
    AtomicAdd Unloads, 1
    Check App.ThreadID = HomeOf, "Unload on the loading thread"
End Sub
Private Sub cmdA_Click()
    Dim i As Long
    AtomicAdd Started, 1
    For i = 1 To 30: DoEvents: Burn 5: Next i      ' the worker unloads the form in the middle
    AtomicAdd Finished, 1
End Sub
