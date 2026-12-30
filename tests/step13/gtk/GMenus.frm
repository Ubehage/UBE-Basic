VERSION 5.00
Begin VB.GtkForm GMenus
   Caption         =   "Menus of GTK"
   ClientHeight    =   3000
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   6000
   Begin VB.GtkTextBox Text1
      Height          =   420
      Left            =   240
      TabIndex        =   0
      Text            =   "Words"
      Top             =   240
      Width           =   2400
   End
   Begin VB.GtkMenu mnuFile
      Caption         =   "&File"
      Begin VB.GtkMenu mnuNew
         Caption         =   "&New"
         Shortcut        =   ^N
      End
      Begin VB.GtkMenu mnuRecent
         Caption         =   "File &1"
         Index           =   0
         Shortcut        =   {F5}
      End
      Begin VB.GtkMenu mnuLine
         Caption         =   "-"
      End
      Begin VB.GtkMenu mnuExit
         Caption         =   "E&xit"
         Enabled         =   0   'False
      End
   End
   Begin VB.GtkMenu mnuView
      Caption         =   "&View"
      Begin VB.GtkMenu mnuBar
         Caption         =   "&Bar"
         Checked         =   -1  'True
      End
      Begin VB.GtkMenu mnuSize
         Caption         =   "&Size"
         Begin VB.GtkMenu mnuSmall
            Caption         =   "&Small"
         End
         Begin VB.GtkMenu mnuBig
            Caption         =   "&Big"
            Shortcut        =   +^{F2}
         End
      End
   End
   Begin VB.GtkMenu mnuPopup
      Caption         =   "Popup"
      Visible         =   0   'False
      Begin VB.GtkMenu mnuCut
         Caption         =   "Cu&t"
      End
      Begin VB.GtkMenu mnuPaste
         Caption         =   "&Paste"
      End
   End
End
Attribute VB_Name = "GMenus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub GtkForm_Resize()
    ' (how high a menu bar is depends on the theme)
    Tell "Resize " & ScaleWidth & " " & IIf(ScaleHeight > 3200, "higher", ScaleHeight)
End Sub

Private Sub Text1_LostFocus()
    Tell "Text1 LostFocus"
End Sub

Private Sub mnuFile_Click()
    Tell "mnuFile Click"
    mnuExit.Enabled = True
End Sub

Private Sub mnuNew_Click()
    Tell "mnuNew Click"
End Sub

Private Sub mnuRecent_Click(Index As Integer)
    Tell "mnuRecent Click " & Index
End Sub

Private Sub mnuExit_Click()
    Tell "mnuExit Click"
End Sub

Private Sub mnuView_Click()
    Tell "mnuView Click"
End Sub

Private Sub mnuBar_Click()
    mnuBar.Checked = Not mnuBar.Checked
    Tell "mnuBar Click " & mnuBar.Checked
End Sub

Private Sub mnuSize_Click()
    Tell "mnuSize Click"
End Sub

Private Sub mnuSmall_Click()
    Tell "mnuSmall Click"
End Sub

Private Sub mnuBig_Click()
    Tell "mnuBig Click"
End Sub

Private Sub mnuPopup_Click()
    Tell "mnuPopup Click"
End Sub

Private Sub mnuCut_Click()
    Tell "mnuCut Click"
End Sub

Private Sub mnuPaste_Click()
    Tell "mnuPaste Click"
End Sub
