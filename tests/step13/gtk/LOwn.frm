VERSION 5.00
Begin VB.Form LOwn
   Caption         =   "Loops, UBE's own form"
   ClientHeight    =   3000
   ClientLeft      =   600
   ClientTop       =   1500
   ClientWidth     =   6000
   Begin VB.TextBox Text1
      Height          =   1200
      Left            =   240
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   240
      Width           =   5400
   End
   Begin VB.PictureBox Pic1
      Height          =   900
      Left            =   240
      ScaleHeight     =   840
      ScaleWidth      =   5340
      TabIndex        =   1
      Top             =   1680
      Width           =   5400
   End
   Begin VB.Timer Steps
      Interval        =   1200
      Left            =   0
      Top             =   0
   End
   Begin VB.Timer Works
      Enabled         =   0   'False
      Interval        =   10
      Left            =   0
      Top             =   0
   End
   Begin VB.Timer Later
      Enabled         =   0   'False
      Interval        =   500
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "LOwn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Steps_Timer()
    NextStep
End Sub

Private Sub Works_Timer()
    Static n As Long
    n = n + 1
    Pic1.Cls
    Pic1.Print "drawn by a timer " & n
End Sub

Private Sub Later_Timer()
    Later.Enabled = False
    SendKeys "{TAB}{ENTER}", False
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = 0 Then Unload LGtk
End Sub
