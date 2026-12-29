VERSION 5.00
Begin VB.Form FDoc
   Caption         =   "Doc"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   3000
   MDIChild        =   -1  'True
   Begin VB.TextBox Text1
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Text            =   "text"
      Top             =   120
      Width           =   900
   End
   Begin VB.Menu mnuEdit
      Caption         =   "&Edit"
      Index           =   0
      Begin VB.Menu mnuCopy
         Caption         =   "&Copy"
      End
   End
End
Attribute VB_Name = "FDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Resize()
    Ev "Resize " & WindowState & " " & ScaleWidth & "x" & ScaleHeight
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Ev "Unload " & Tag
End Sub
