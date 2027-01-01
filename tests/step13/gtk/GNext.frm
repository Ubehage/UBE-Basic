VERSION 5.00
Begin VB.GtkForm GNext
   Caption = "Next of GTK"
   ClientHeight = 1500
   ClientLeft = 9000
   ClientTop = 2000
   ClientWidth = 3000
   StartUpPosition = 0
   Begin VB.GtkTextBox Text1
      Height = 420
      Left = 200
      Top = 200
      Width = 2000
   End
End
Attribute VB_Name = "GNext"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub GtkForm_Activate()
    Note "Activate"
End Sub
Private Sub GtkForm_Resize()
    Note "Resize"
End Sub
Private Sub Text1_GotFocus()
    Note "GotFocus"
End Sub
