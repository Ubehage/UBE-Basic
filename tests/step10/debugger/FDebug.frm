VERSION 5.00
Begin VB.Form FDebug 
   Caption         =   "Debugged"
   ClientHeight    =   1800
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3600
   ScaleHeight     =   1800
   ScaleWidth      =   3600
   Begin VB.Timer Tick 
      Interval        =   20
      Left            =   2880
      Top             =   120
   End
   Begin VB.CommandButton Press 
      Caption         =   "Press"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "FDebug"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTicks As Long
Private mPresses As Long

Private Sub Form_Load()
    mTicks = 0
    Me.Caption = "Loaded"
End Sub

Private Sub Press_Click()
    mPresses = mPresses + 1
    If mPresses = 2 Then Unload Me
End Sub

Private Sub Tick_Timer()
    mTicks = mTicks + 1
    If mTicks > 5 Then Press.Value = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "unload"; mTicks; mPresses
End Sub
