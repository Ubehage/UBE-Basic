VERSION 5.00
Begin VB.UserControl Holder
   AutoRedraw      =   -1  'True
   BackStyle       =   0  'Transparent
   ClientHeight    =   1500
   ClientWidth     =   1500
   ScaleHeight     =   100
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   100
   Begin VB.TextBox Text1
      Height          =   300
      Left            =   150
      TabIndex        =   0
      Text            =   "text"
      Top             =   150
      Width           =   900
   End
   Begin VB.Label Label1
      BackStyle       =   0  'Transparent
      Caption         =   "a label"
      Height          =   240
      Left            =   150
      TabIndex        =   1
      Top             =   1125
      Width           =   900
   End
End
Attribute VB_Name = "Holder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event Click()
Public Event MouseMove(X As Single, Y As Single)
' Constituents, and drawings in memory.
Private Sub UserControl_Initialize()
    FillStyle = 0: FillColor = vbCyan
    Circle (70, 55), 15
End Sub

Private Sub Label1_Click()
    RaiseEvent Click
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click
End Sub
