VERSION 5.00
Begin VB.GtkForm GBox
   Caption         =   "Rests"
   ClientHeight    =   1200
   ClientLeft      =   1260
   ClientTop       =   1545
   ClientWidth     =   4200
   ScaleHeight     =   1200
   ScaleWidth      =   4200
   StartUpPosition =   0
   Begin VB.GtkTextBox Text1
      Height          =   420
      Left            =   600
      TabIndex        =   0
      Top             =   240
      Width           =   2400
   End
   Begin VB.GtkTimer Timer1
      Enabled         =   0   'False
      Interval        =   400
      Left            =   120
      Top             =   120
   End
   Begin VB.GtkTimer Timer2
      Interval        =   30
      Left            =   120
      Top             =   600
   End
   Begin VB.GtkMenu mnuAll
      Caption         =   "All"
      Begin VB.GtkMenu mnuOne
         Caption         =   "One"
      End
   End
End
Attribute VB_Name = "GBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Note As String

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Unload Me
End Sub

Private Sub Timer2_Timer()
    Ticks = Ticks + 1
End Sub
