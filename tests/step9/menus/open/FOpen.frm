VERSION 5.00
Begin VB.Form FOpen
   Caption         =   "Open menus"
   ClientHeight    =   4500
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   6000
   Begin VB.Timer tmrStep
      Enabled         =   0   'False
      Interval        =   60
      Left            =   3000
      Top             =   3000
   End
   Begin VB.Timer tmrPop
      Enabled         =   0   'False
      Interval        =   20
      Left            =   3600
      Top             =   3000
   End
   Begin VB.Menu mnuFile
      Caption         =   "&File"
      Begin VB.Menu mnuOne
         Caption         =   "&One"
      End
      Begin VB.Menu mnuTwo
         Caption         =   "&Two"
      End
      Begin VB.Menu mnuThree
         Caption         =   "T&hree"
      End
      Begin VB.Menu mnuItem
         Caption         =   "Item 0"
         Index           =   0
      End
      Begin VB.Menu mnuLine
         Caption         =   "-"
      End
      Begin VB.Menu mnuSub
         Caption         =   "&Sub"
         Begin VB.Menu mnuS1
            Caption         =   "S one"
         End
         Begin VB.Menu mnuS2
            Caption         =   "S two"
         End
         Begin VB.Menu mnuSItem
            Caption         =   "S item 0"
            Index           =   0
         End
      End
      Begin VB.Menu mnuLast
         Caption         =   "&Last"
      End
   End
   Begin VB.Menu mnuEdit
      Caption         =   "&Edit"
      Begin VB.Menu mnuCut
         Caption         =   "Cut"
      End
      Begin VB.Menu mnuCopy
         Caption         =   "Copy"
      End
   End
   Begin VB.Menu mnuPop
      Caption         =   "&Popup"
      Visible         =   0   'False
      Begin VB.Menu mnuP1
         Caption         =   "P one"
      End
      Begin VB.Menu mnuP2
         Caption         =   "P two"
      End
      Begin VB.Menu mnuPItem
         Caption         =   "P item 0"
         Index           =   0
      End
   End
End
Attribute VB_Name = "FOpen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' A menu that changes while it is open (README.md). The Timer plays the steps of MOpen: it runs while the menu is open.

Private Sub tmrStep_Timer()
    NextStep
End Sub

Private Sub tmrPop_Timer()
    tmrPop.Enabled = False
    PopupMenu mnuPop, 0, 300, 300
    Ev "popup is over"
End Sub

Private Sub mnuFile_Click()
    Ev "File opens"
End Sub
Private Sub mnuOne_Click()
    Ev "Click One"
End Sub
Private Sub mnuTwo_Click()
    Ev "Click Two"
End Sub
Private Sub mnuThree_Click()
    Ev "Click Three"
End Sub
Private Sub mnuItem_Click(Index As Integer)
    Ev "Click Item(" & Index & ")"
End Sub
Private Sub mnuSub_Click()
    Ev "Sub opens"
End Sub
Private Sub mnuS1_Click()
    Ev "Click S1"
End Sub
Private Sub mnuS2_Click()
    Ev "Click S2"
End Sub
Private Sub mnuSItem_Click(Index As Integer)
    Ev "Click SItem(" & Index & ")"
End Sub
Private Sub mnuLast_Click()
    Ev "Click Last"
End Sub
Private Sub mnuEdit_Click()
    Ev "Edit opens"
End Sub
Private Sub mnuCut_Click()
    Ev "Click Cut"
End Sub
Private Sub mnuCopy_Click()
    Ev "Click Copy"
End Sub
Private Sub mnuP1_Click()
    Ev "Click P1"
End Sub
Private Sub mnuP2_Click()
    Ev "Click P2"
End Sub
Private Sub mnuPItem_Click(Index As Integer)
    Ev "Click PItem(" & Index & ")"
End Sub
