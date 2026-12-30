VERSION 5.00
Begin VB.Form FOther 
   Caption         =   "Other"
   ClientHeight    =   1800
   ClientLeft      =   6600
   ClientTop       =   900
   ClientWidth     =   3600
   Begin VB.Timer Timer1 
      Interval        =   20
      Left            =   3000
      Top             =   200
   End
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   200
      Text            =   "other"
      Top             =   200
      Width           =   2500
   End
End
Attribute VB_Name = "FOther"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public CloseAt As Long           ' the tick that closes it, 0 for none
Private mTicks As Long
Private mChanges As Long

Private Sub Form_Load()
    LoadThread = App.ThreadID
End Sub

Private Sub Timer1_Timer()
    mTicks = mTicks + 1
    Ticks = Ticks + 1
    TickThread = App.ThreadID
    If CloseAt > 0 And mTicks >= CloseAt Then Unload Me
End Sub

Private Sub Text1_Change()
    mChanges = mChanges + 1
End Sub

Public Property Get Changes() As Long
    Changes = mChanges
End Property
