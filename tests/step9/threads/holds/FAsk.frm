VERSION 5.00
Begin VB.Form FAsk 
   Caption         =   "Ask"
   ClientHeight    =   1200
   ClientLeft      =   5400
   ClientTop       =   600
   ClientWidth     =   3600
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   400
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1200
   End
   Begin VB.TextBox txtState 
      Height          =   315
      Left            =   1500
      TabIndex        =   1
      Top             =   120
      Width           =   1900
   End
   Begin VB.Timer tmrAsk 
      Enabled         =   0   'False
      Interval        =   300
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "FAsk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Activate()
    If gWay = "activate" Then Answer
End Sub

Private Sub cmdOK_Click()
    Answer
End Sub

Private Sub cmdOK_LostFocus()
    If gWay = "focus" Then Answer
End Sub

Private Sub txtState_Change()
    AtomicAdd gEvents, 1
    InLock 1, 0
End Sub

Private Sub tmrAsk_Timer()
    tmrAsk.Enabled = False
    Select Case gWay
    Case "timer": Answer
    Case "focus": cmdOK.SetFocus: txtState.SetFocus
    Case "print"
        Printer.Print "from the dialog"
        Me.Hide
    Case "far"                              ' (a circle: dialogcircle)
        gForm(3).txtPlain.Text = "d" & gForm(3).txtPlain.Text
        Me.Hide
    End Select
End Sub

' What a dialog does at its end: it hides, and then stores what was chosen.
Private Sub Answer()
    If gInLock Then InLock 1, 0
    Me.Hide
    Nap 100
    AtomicExchange gAnswer, 5
End Sub
