VERSION 5.00
Begin VB.UserControl Ring
   ClientHeight    =   500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2500
   Begin VB.Label Label1
      Caption         =   "-"
      Height          =   300
      Left            =   0
      Top             =   0
      Width           =   2000
   End
End
Attribute VB_Name = "Ring"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents O As UbeHear.Caller
Attribute O.VB_VarHelpID = -1
Public Heard As Long

Private Sub O_Asks(ByVal N As Long, Answer As Long)
    Answer = Told(N)
End Sub

Public Function Told(ByVal N As Long) As Long
    Heard = Heard + 1
    Label1.Caption = N
    Told = N
End Function
