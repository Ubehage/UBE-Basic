VERSION 5.00
Begin VB.GtkForm GLists
   Caption         =   "Lists of GTK"
   ClientHeight    =   5400
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   7200
   Begin VB.GtkListBox List1
      Height          =   1935
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2055
   End
   Begin VB.GtkListBox List2
      Height          =   1935
      Left            =   2535
      MultiSelect     =   1  'Simple
      TabIndex        =   1
      Top             =   240
      Width           =   2055
   End
   Begin VB.GtkListBox List3
      Height          =   1935
      Left            =   4830
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   240
      Width           =   2055
   End
   Begin VB.GtkListBox List4
      Height          =   1215
      Left            =   240
      MultiSelect     =   2  'Extended
      TabIndex        =   3
      Top             =   2400
      Width           =   2055
   End
   Begin VB.GtkListBox List5
      Columns         =   2
      Height          =   1335
      IntegralHeight  =   0   'False
      Left            =   240
      TabIndex        =   7
      Top             =   3780
      Width           =   2055
   End
   Begin VB.GtkComboBox Combo1
      Height          =   420
      Left            =   2535
      Text            =   "Pear"
      TabIndex        =   4
      Top             =   2400
      Width           =   2055
   End
   Begin VB.GtkComboBox Combo2
      Height          =   420
      Left            =   4830
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2400
      Width           =   2055
   End
   Begin VB.GtkComboBox Combo3
      Height          =   1935
      Left            =   2535
      Style           =   1  'Simple Combo
      Text            =   ""
      TabIndex        =   6
      Top             =   3000
      Width           =   4350
   End
End
Attribute VB_Name = "GLists"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Scrolls As Long              ' (how often depends on the height of the rows)

Public IsActive As Boolean

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub List1_Click()
    Tell "List1 Click " & List1.ListIndex & " " & List1.Text
End Sub

Private Sub List1_DblClick()
    Tell "List1 DblClick " & List1.ListIndex
End Sub

Private Sub List1_Scroll()
    Scrolls = Scrolls + 1
End Sub

Private Sub List2_Click()
    Tell "List2 Click " & List2.ListIndex & " " & List2.SelCount
End Sub

Private Sub List3_Click()
    Tell "List3 Click " & List3.ListIndex
End Sub

Private Sub List3_ItemCheck(Item As Long)
    Tell "List3 ItemCheck " & Item & " " & List3.Selected(Item)
End Sub

Private Sub List4_Click()
    Tell "List4 Click " & List4.ListIndex & " " & List4.SelCount
End Sub

Private Sub List5_Click()
    Tell "List5 Click"
End Sub

Private Sub Combo1_Change()
    Tell "Combo1 Change " & Combo1.Text & " " & Combo1.ListIndex
End Sub

Private Sub Combo1_Click()
    Tell "Combo1 Click " & Combo1.Text & " " & Combo1.ListIndex
End Sub

Private Sub Combo1_DropDown()
    Tell "Combo1 DropDown"
End Sub

Private Sub Combo2_Click()
    Tell "Combo2 Click " & Combo2.Text & " " & Combo2.ListIndex
End Sub

Private Sub Combo2_DropDown()
    Tell "Combo2 DropDown"
End Sub

Private Sub Combo3_Click()
    Tell "Combo3 Click " & Combo3.Text
End Sub
