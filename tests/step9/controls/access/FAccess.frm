VERSION 5.00
Begin VB.Form FAccess 
   Caption         =   "Access"
   ClientHeight    =   2400
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   4800
   ScaleHeight     =   2400
   ScaleWidth      =   4800
   Begin VB.Timer Timer1 
      Interval        =   700
      Left            =   4200
      Top             =   1800
   End
   Begin VB.CommandButton Plain 
      Caption         =   "&Plain"
      Height          =   390
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1500
   End
   Begin VB.Frame Closed 
      Caption         =   "Disabled"
      Enabled         =   0   'False
      Height          =   900
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   2100
      Begin VB.CommandButton Inner 
         Caption         =   "&Tools"
         Height          =   390
         Left            =   120
         TabIndex        =   2
         Top             =   300
         Width           =   1500
      End
   End
   Begin VB.Frame Away 
      Caption         =   "Hidden"
      Height          =   900
      Left            =   2400
      TabIndex        =   3
      Top             =   600
      Visible         =   0   'False
      Width           =   2100
      Begin VB.CommandButton Unseen 
         Caption         =   "&Unseen"
         Height          =   390
         Left            =   120
         TabIndex        =   4
         Top             =   300
         Width           =   1500
      End
   End
   Begin VB.Menu MTools 
      Caption         =   "&Tools"
      Begin VB.Menu MOne 
         Caption         =   "&One"
      End
   End
   Begin VB.Menu MUse 
      Caption         =   "&Use"
      Begin VB.Menu MTwo 
         Caption         =   "T&wo"
      End
   End
End
Attribute VB_Name = "FAccess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Alt and a letter: controls in a disabled or hidden frame do not take it, so the menu gets it. The caption tells the result.
Option Explicit
Private mStep As Long
Private mSeen As String

Private Sub Timer1_Timer()
    mStep = mStep + 1
    Select Case mStep
    Case 1: Press1 vbKeyP, True
    Case 2: Press1 vbKeyT, True
    Case 3: Press1 vbKeyO, False
    Case 4: Press1 vbKeyU, True
    Case 5: Press1 vbKeyW, False
    Case 6
        Timer1.Enabled = False
        Caption = IIf(mSeen = " Plain One Two", "good:", "WRONG:") & mSeen
    End Select
End Sub

Private Sub Press1(ByVal Key As Long, ByVal WithAlt As Boolean)
    Inputs.KeyPress Key, IIf(WithAlt, 18, 0)
End Sub

Private Sub Plain_Click()
    mSeen = mSeen & " Plain"
End Sub

Private Sub Inner_Click()
    mSeen = mSeen & " Inner"
End Sub

Private Sub Unseen_Click()
    mSeen = mSeen & " Unseen"
End Sub

Private Sub MOne_Click()
    mSeen = mSeen & " One"
End Sub

Private Sub MTwo_Click()
    mSeen = mSeen & " Two"
End Sub
