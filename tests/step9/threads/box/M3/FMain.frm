VERSION 5.00
Begin VB.Form FMain
   Caption = "M3 event of a user control"
   ClientWidth = 4500
   ClientHeight = 1500
   StartUpPosition = 2
   Begin Boxed.Bar barA
      Left = 120
      Top = 120
      Width = 1500
      Height = 300
      TabIndex = 0
   End
   Begin VB.TextBox txtA
      Left = 120
      Top = 600
      Width = 1500
      Height = 330
      TabIndex = 1
      Text = ""
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub barA_Changed()
    Note ":: barA_Changed on " & IIf(App.ThreadID = MainID, "the forms' thread", "the worker")
End Sub
Private Sub txtA_Change()
    Note ":: txtA_Change on " & IIf(App.ThreadID = MainID, "the forms' thread", "the worker")
End Sub
