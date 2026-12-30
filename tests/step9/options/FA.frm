VERSION 5.00
Begin VB.Form FA 
   Caption         =   "Options"
   ClientHeight    =   4600
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   6600
   LinkTopic       =   "FA"
   ScaleHeight     =   4600
   ScaleWidth      =   6600
   Begin VB.TextBox T1 
      Height          =   285
      Left            =   1800
      TabIndex        =   0
      Text            =   "text"
      Top             =   4200
      Width           =   1200
   End
   Begin VB.OptionButton A1 
      Caption         =   "A1"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   300
      Value           =   -1  'True
      Width           =   1200
   End
   Begin VB.OptionButton A2 
      Caption         =   "A2"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Value           =   -1  'True
      Width           =   1200
   End
   Begin VB.OptionButton A3 
      Caption         =   "A3"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   900
      Width           =   1200
   End
   Begin VB.OptionButton A4 
      Caption         =   "A4"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Value           =   -1  'True
      Width           =   1200
   End
   Begin VB.OptionButton A5 
      Caption         =   "A5"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   1500
      Width           =   1200
   End
   Begin VB.CheckBox K1 
      Caption         =   "K1"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   4200
      Value           =   1  'Checked
      Width           =   1200
   End
   Begin VB.Frame F1 
      Caption         =   "F1"
      Height          =   1300
      Left            =   1700
      TabIndex        =   7
      Top             =   120
      Width           =   1500
      Begin VB.OptionButton P1 
         Caption         =   "P1"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton P2 
         Caption         =   "P2"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton P3 
         Caption         =   "P3"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   900
         Width           =   1200
      End
   End
   Begin VB.PictureBox B1 
      Height          =   1300
      Left            =   3300
      TabIndex        =   11
      Top             =   120
      Width           =   1500
      Begin VB.OptionButton Q1 
         Caption         =   "Q1"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   300
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton Q2 
         Caption         =   "Q2"
         Height          =   255
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   600
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton Q3 
         Caption         =   "Q3"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   900
         Width           =   1200
      End
   End
   Begin VB.Frame F2 
      Caption         =   "F2"
      Height          =   1300
      Left            =   4900
      TabIndex        =   15
      Top             =   120
      Width           =   1500
      Begin VB.OptionButton R 
         Caption         =   "R2"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   16
         Top             =   300
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton R 
         Caption         =   "R0"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   17
         Top             =   600
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton R 
         Caption         =   "R1"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   18
         Top             =   900
         Width           =   1200
      End
   End
   Begin VB.Frame F3 
      Caption         =   "F3"
      Height          =   1300
      Left            =   1700
      TabIndex        =   19
      Top             =   1600
      Width           =   1500
      Begin VB.OptionButton S1 
         Caption         =   "S1"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   300
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton S2 
         Caption         =   "S2"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   600
         Width           =   1200
      End
   End
   Begin VB.Frame F4 
      Caption         =   "F4"
      Height          =   1300
      Left            =   3300
      TabIndex        =   22
      Top             =   1600
      Width           =   1500
      Begin VB.OptionButton U1 
         Caption         =   "U1"
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   300
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.OptionButton U2 
         Caption         =   "U2"
         Enabled         =   0   'False
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   600
         Value           =   -1  'True
         Width           =   1200
      End
      Begin VB.OptionButton U3 
         Caption         =   "U3"
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   900
         Width           =   1200
      End
   End
End
Attribute VB_Name = "FA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Initialize()
    Say "Initialize"
End Sub

Private Sub Form_Load()
    Say "Load"
    Tell "in Load"
End Sub

Private Sub Form_Activate()
    Say "Activate"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Say "Unload"
End Sub

Private Sub T1_Change()
    Say "T1_Change"
End Sub

Private Sub K1_Click()
    Say "K1_Click " & K1.Value
End Sub

Private Sub A1_Click()
    Clicked "A1"
End Sub

Private Sub A1_GotFocus()
    Say "A1_GotFocus"
End Sub

Private Sub A2_Click()
    Clicked "A2"
End Sub

Private Sub A2_GotFocus()
    Say "A2_GotFocus"
End Sub

Private Sub A3_Click()
    Clicked "A3"
End Sub

Private Sub A3_GotFocus()
    Say "A3_GotFocus"
End Sub

Private Sub A4_Click()
    Clicked "A4"
End Sub

Private Sub A4_GotFocus()
    Say "A4_GotFocus"
End Sub

Private Sub A5_Click()
    Clicked "A5"
End Sub

Private Sub A5_GotFocus()
    Say "A5_GotFocus"
End Sub

Private Sub P1_Click()
    Clicked "P1"
End Sub

Private Sub P1_GotFocus()
    Say "P1_GotFocus"
End Sub

Private Sub P2_Click()
    Clicked "P2"
End Sub

Private Sub P2_GotFocus()
    Say "P2_GotFocus"
End Sub

Private Sub P3_Click()
    Clicked "P3"
End Sub

Private Sub P3_GotFocus()
    Say "P3_GotFocus"
End Sub

Private Sub Q1_Click()
    Clicked "Q1"
End Sub

Private Sub Q1_GotFocus()
    Say "Q1_GotFocus"
End Sub

Private Sub Q2_Click()
    Clicked "Q2"
End Sub

Private Sub Q2_GotFocus()
    Say "Q2_GotFocus"
End Sub

Private Sub Q3_Click()
    Clicked "Q3"
End Sub

Private Sub Q3_GotFocus()
    Say "Q3_GotFocus"
End Sub

Private Sub S1_Click()
    Clicked "S1"
End Sub

Private Sub S1_GotFocus()
    Say "S1_GotFocus"
End Sub

Private Sub S2_Click()
    Clicked "S2"
End Sub

Private Sub S2_GotFocus()
    Say "S2_GotFocus"
End Sub

Private Sub U1_Click()
    Clicked "U1"
End Sub

Private Sub U1_GotFocus()
    Say "U1_GotFocus"
End Sub

Private Sub U2_Click()
    Clicked "U2"
End Sub

Private Sub U2_GotFocus()
    Say "U2_GotFocus"
End Sub

Private Sub U3_Click()
    Clicked "U3"
End Sub

Private Sub U3_GotFocus()
    Say "U3_GotFocus"
End Sub

Private Sub R_Click(Index As Integer)
    Clicked "R" & Index
End Sub
