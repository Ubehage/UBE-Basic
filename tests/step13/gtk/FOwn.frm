VERSION 5.00
Begin VB.Form FOwn
   Caption         =   "UBE's own"
   ClientHeight    =   1500
   ClientLeft      =   9000
   ClientTop       =   1500
   ClientWidth     =   3600
   Begin VB.CommandButton Command1
      Caption         =   "&Own"
      Height          =   420
      Left            =   1200
      TabIndex        =   0
      Top             =   480
      Width           =   1215
   End
End
Attribute VB_Name = "FOwn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    Tell "Own Click"
End Sub
