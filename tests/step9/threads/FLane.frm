VERSION 5.00
Begin VB.Form FLane 
   Caption         =   "Lane"
   ClientHeight    =   1800
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   3600
   MDIChild        =   -1  'True
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2400
   End
End
Attribute VB_Name = "FLane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    AddOne
End Sub

Private Sub Form_Unload(Cancel As Integer)
    AddOne
End Sub
