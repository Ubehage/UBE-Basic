VERSION 5.00
Begin VB.Form FRest 
   Caption         =   "Rest"
   ClientHeight    =   900
   ClientLeft      =   1260
   ClientTop       =   1545
   ClientWidth     =   3600
   ScaleHeight     =   900
   ScaleWidth      =   3600
   Begin VB.TextBox Box 
      Height          =   315
      Index           =   0
      Left            =   600
      TabIndex        =   0
      Top             =   120
      Width           =   1200
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   300
      Left            =   120
      Top             =   120
   End
   Begin VB.Menu mnuAll 
      Caption         =   "All"
      Begin VB.Menu mnuOne 
         Caption         =   "One"
      End
   End
End
Attribute VB_Name = "FRest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Note As String

Private Sub Form_Load()
    If gFail Then gFail = False: Unload Me
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Unload Me
End Sub

Public Sub Finish()
    Unload Me
End Sub
