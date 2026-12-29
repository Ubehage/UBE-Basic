VERSION 5.00
Begin VB.Form FMain
   Caption         =   "Demo"
   ClientHeight    =   2400
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   4200
   ScaleHeight     =   2400
   ScaleWidth      =   4200
   Begin VB.CommandButton Command1
      Caption         =   "Divide"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label Label1
      Caption         =   "Nothing yet"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   360
      Width           =   3000
   End
End
Attribute VB_Name = "FMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    Dim a As Long, b As Long
    a = 10
    Label1.Caption = "Pressed"
    Label1.Caption = CStr(a / b)
End Sub
