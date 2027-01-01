VERSION 5.00
Begin VB.Form FMain
   Caption = "P09 menus"
   ClientWidth = 6000
   ClientHeight = 3000
   StartUpPosition = 2
   Begin VB.PictureBox picA
      Left = 120
      Top = 600
      Width = 1500
      Height = 900
      TabIndex = 0
   End
   Begin VB.Menu mnuFile
      Caption = "&File"
      Begin VB.Menu mnuOne
         Caption = "&One"
      End
      Begin VB.Menu mnuTwo
         Caption = "&Two"
      End
      Begin VB.Menu mnuItem
         Caption = "Item 0"
         Index = 0
      End
   End
   Begin VB.Menu mnuPop
      Caption = "&Popup"
      Visible = 0
      Begin VB.Menu mnuP1
         Caption = "First"
      End
      Begin VB.Menu mnuP2
         Caption = "Second"
      End
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Public Ones As Long, Items As Long, Pops As Long, PopBack As Long
Private Sub mnuOne_Click()
    Ones = Ones + 1
End Sub
Private Sub mnuItem_Click(Index As Integer)
    Items = Items + 1
End Sub
Private Sub mnuP1_Click()
    Pops = Pops + 1
End Sub
Private Sub picA_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbRightButton Then PopupMenu mnuPop: PopBack = PopBack + 1
End Sub
