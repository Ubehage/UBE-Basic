VERSION 5.00
Begin VB.Form FKeep
   ClientHeight    =   8100
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11700
   Begin VB.PictureBox P1
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   8100
      Left            =   0
      Top             =   0
      Width           =   11700
   End
   Begin VB.Timer Tick
      Enabled         =   0   'False
      Interval        =   60
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "FKeep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Tick_Timer()
    NextStep
End Sub
