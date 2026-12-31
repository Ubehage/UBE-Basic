VERSION 5.00
Begin VB.Form FBusy
   Caption         =   "Busy"
   ClientHeight    =   2000
   ClientWidth     =   4000
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1
      Height          =   400
      Left            =   200
      Text            =   "text"
      Top             =   200
      Width           =   2000
   End
End
Attribute VB_Name = "FBusy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Text1_Change()
    Changes = Changes + 1
End Sub
