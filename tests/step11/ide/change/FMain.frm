VERSION 5.00
Begin VB.Form FMain
   Caption         =   "Change"
   ClientHeight    =   1800
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4200
   LinkTopic       =   "FMain"
   ScaleHeight     =   1800
   ScaleWidth      =   4200
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Press
      Caption         =   "Press"
      Height          =   420
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1500
   End
End
Attribute VB_Name = "FMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTimes As Long

Private Sub Press_Click()
    mTimes = mTimes + 1
    Caption = "Pressed " & mTimes
End Sub
