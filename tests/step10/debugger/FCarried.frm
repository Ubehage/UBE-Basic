VERSION 5.00
Begin VB.Form FCarried 
   Caption         =   "Carried"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3000
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   100
      TabIndex        =   0
      Top             =   100
      Width           =   2000
   End
   Begin VB.Label Label1 
      Caption         =   "label"
      Height          =   300
      Left            =   100
      TabIndex        =   1
      Top             =   600
      Width           =   2000
   End
End
Attribute VB_Name = "FCarried"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Changes As Long

Private Sub Text1_Change()
    Dim now_ As String
    now_ = Text1.Text
    Label1.Caption = now_
    Changes = Changes + 1
End Sub

Public Function Twice(ByVal N As Long) As Long
    Twice = 2 * N
End Function
