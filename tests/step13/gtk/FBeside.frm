VERSION 5.00
Begin VB.Form FBeside
   Caption = "Beside"
   ClientHeight = 1500
   ClientLeft = 9000
   ClientTop = 5000
   ClientWidth = 3000
   StartUpPosition = 0
   Begin VB.TextBox Text1
      Height = 420
      Left = 200
      Top = 200
      Width = 2000
   End
End
Attribute VB_Name = "FBeside"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Activate()
    Note "Activate"
End Sub
Private Sub Form_Resize()
    Note "Resize"
End Sub
Private Sub Text1_GotFocus()
    Note "GotFocus"
End Sub
