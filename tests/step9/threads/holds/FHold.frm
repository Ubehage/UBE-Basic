VERSION 5.00
Begin VB.Form FHold 
   Caption         =   "Holds"
   ClientHeight    =   1400
   ClientLeft      =   300
   ClientTop       =   600
   ClientWidth     =   3600
   Begin VB.TextBox txtLock 
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1500
   End
   Begin VB.TextBox txtPlain 
      Height          =   315
      Left            =   1800
      TabIndex        =   1
      Top             =   120
      Width           =   1500
   End
   Begin VB.TextBox txtCalls 
      Height          =   315
      Left            =   120
      TabIndex        =   2
      Top             =   600
      Width           =   1500
   End
   Begin VB.TextBox txtMutex 
      Height          =   315
      Left            =   1800
      TabIndex        =   3
      Top             =   600
      Width           =   1500
   End
   Begin VB.ListBox lstAll 
      Height          =   300
      Left            =   120
      TabIndex        =   4
      Top             =   1000
      Width           =   1500
   End
   Begin VB.Label lblAll 
      Caption         =   "-"
      Height          =   250
      Left            =   1800
      TabIndex        =   5
      Top             =   1050
      Width           =   1500
   End
   Begin VB.Timer tmrBusy 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "FHold"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Other As FHold                       ' the form that txtCalls_Change uses
Public Paints As Long

Private Sub Form_Paint()
    Paints = Paints + 1
    If gPaintLocks And Me Is gForm(1) Then InLock 1, 0
    ForeColor = vbBlue
    Line (0, 0)-(ScaleWidth, ScaleHeight)
End Sub

Private Sub txtLock_Change()
    InLock 1, gStay
End Sub

Private Sub txtPlain_Change()
    AtomicAdd gEvents, 1
    Nap gStay
End Sub

Private Sub txtCalls_Change()
    AtomicAdd gEvents, 1
    If Not Other Is Nothing Then Other.txtPlain.Text = txtCalls.Text
End Sub

' One event takes the Mutex, the next one gives it back.
Private Sub txtMutex_Change()
    If txtMutex.Text = "take" Then gGate(1).Enter
    If txtMutex.Text = "give" Then gGate(1).Leave
End Sub

Private Sub tmrBusy_Timer()
    tmrBusy.Enabled = False
    Note "the thread of the form computes"
    Burn gStay
    Note "and has ended that"
End Sub
