VERSION 5.00
Begin VB.Form FMain
   Caption = "M5 menu and Enter"
   ClientWidth = 6000
   ClientHeight = 3000
   StartUpPosition = 2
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
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Public Ones As Long, Others As Long
Private Sub mnuOne_Click()
    Ones = Ones + 1
End Sub
Private Sub mnuTwo_Click()
    Others = Others + 1
End Sub
Private Sub mnuItem_Click(Index As Integer)
    Others = Others + 1
End Sub
