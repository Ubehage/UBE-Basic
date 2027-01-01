VERSION 5.00
Begin VB.Form FDoc
   Caption = "doc"
   ClientWidth = 3000
   ClientHeight = 1800
   MDIChild = -1
   Begin VB.TextBox txtD
      Left = 0
      Top = 0
      Width = 3000
      Height = 1200
      TabIndex = 0
      Text = ""
      MultiLine = -1
   End
End
Attribute VB_Name = "FDoc"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub Form_Load()
    AtomicAdd Loaded, 1
    Check App.ThreadID = MainID, "child loads on the forms' thread"
End Sub
Private Sub Form_Unload(Cancel As Integer)
    AtomicAdd Gone, 1
End Sub
