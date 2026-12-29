VERSION 5.00
Begin VB.Form FIdle 
   Caption         =   "Idle"
   ClientHeight    =   1200
   ClientLeft      =   60
   ClientTop       =   600
   ClientWidth     =   3600
   ScaleHeight     =   1200
   ScaleWidth      =   3600
   Begin VB.CommandButton Press 
      Caption         =   "Press"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "FIdle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mPresses As Long

Private Sub Press_Click()
    mPresses = mPresses + 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "presses"; mPresses
End Sub
