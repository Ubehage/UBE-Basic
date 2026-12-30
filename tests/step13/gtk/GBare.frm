VERSION 5.00
Begin VB.GtkForm GBare
   Caption         =   "No control for the keys"
   ClientHeight    =   1500
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   4500
   Begin VB.GtkLabel Label1
      Caption         =   "A label only"
      Height          =   300
      Left            =   240
      Top             =   240
      Width           =   2400
   End
End
Attribute VB_Name = "GBare"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub GtkForm_KeyDown(KeyCode As Integer, Shift As Integer)
    Tell "GBare KeyDown " & KeyCode & " " & Shift
End Sub

Private Sub GtkForm_KeyPress(KeyAscii As Integer)
    Tell "GBare KeyPress " & KeyAscii
End Sub

Private Sub GtkForm_KeyUp(KeyCode As Integer, Shift As Integer)
    Tell "GBare KeyUp " & KeyCode & " " & Shift
End Sub
