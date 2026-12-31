VERSION 5.00
Begin VB.Form FRest 
   BorderStyle     =   0  'None
   Caption         =   "Resting"
   ClientHeight    =   4500
   ClientLeft      =   3000
   ClientTop       =   3000
   ClientWidth     =   6000
   ScaleHeight     =   300
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   400
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      Height          =   80
      Left            =   60
      MultiLine       =   -1  'True
      Top             =   60
      Visible         =   0   'False
      Width           =   100
   End
   Begin VB.PictureBox Picture1 
      Height          =   100
      Left            =   50
      ScaleHeight     =   96
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   116
      Top             =   50
      Visible         =   0   'False
      Width           =   120
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   30
      Left            =   250
      Top             =   20
      Width           =   100
   End
   Begin VB.CommandButton Many 
      Caption         =   "Many"
      Height          =   20
      Index           =   0
      Left            =   250
      Top             =   60
      Width           =   60
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   60
      Left            =   70
      Top             =   70
      Visible         =   0   'False
      Width           =   80
   End
End
Attribute VB_Name = "FRest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Form.move", Button, X, Y
End Sub

Private Sub Form_MouseEnter()
    Note1 "Form.enter"
End Sub

Private Sub Form_MouseLeave()
    Note1 "Form.leave"
End Sub

Private Sub Text1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Text1.move", Button, X, Y
End Sub

Private Sub Text1_MouseEnter()
    Note1 "Text1.enter"
End Sub

Private Sub Text1_MouseLeave()
    Note1 "Text1.leave"
End Sub

Private Sub Picture1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Picture1.move", Button, X, Y
End Sub

Private Sub Picture1_MouseEnter()
    Note1 "Picture1.enter"
End Sub

Private Sub Picture1_MouseLeave()
    Note1 "Picture1.leave"
End Sub

Private Sub Command1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Command1.move", Button, X, Y
End Sub

Private Sub Command1_MouseEnter()
    Note1 "Command1.enter"
End Sub

Private Sub Command1_MouseLeave()
    Note1 "Command1.leave"
End Sub

Private Sub Many_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Many.move", Button, X, Y
End Sub

Private Sub Many_MouseEnter(Index As Integer)
    Note1 "Many.enter"
End Sub

Private Sub Many_MouseLeave(Index As Integer)
    Note1 "Many.leave"
End Sub

Private Sub Label1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note "Label1.move", Button, X, Y
End Sub

Private Sub Label1_MouseEnter()
    Note1 "Label1.enter"
End Sub

Private Sub Label1_MouseLeave()
    Note1 "Label1.leave"
End Sub

Private Sub Command1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note1 "Command1.down"
End Sub

Private Sub Command1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Note1 "Command1.up"
End Sub

Private Sub Command1_Click()
    Note1 "Command1.click"
End Sub
