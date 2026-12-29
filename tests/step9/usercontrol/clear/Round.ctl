VERSION 5.00
Begin VB.UserControl Round
   BackColor       =   &H000000FF&
   BackStyle       =   0  'Transparent
   ForeColor       =   &H00FFFFFF&
   ClientHeight    =   1500
   ClientWidth     =   1500
   ScaleHeight     =   100
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   100
   Begin VB.PictureBox Pic
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FF00FF&
      BorderStyle     =   0  'None
      Height          =   1500
      Left            =   0
      ScaleHeight     =   100
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   100
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1500
   End
End
Attribute VB_Name = "Round"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event Click()
Public Event MouseMove(X As Single, Y As Single)
' A round control: its mask is a circle, and a hole in it.
Private Sub UserControl_Initialize()
    Pic.FillStyle = 0
    Pic.FillColor = vbBlack
    Pic.Circle (50, 50), 45, vbBlack
    Pic.FillColor = vbMagenta
    Pic.Circle (50, 70), 12, vbMagenta
    MaskColor = vbMagenta
    Set MaskPicture = Pic.Image
End Sub

Private Sub UserControl_Paint()
    CurrentX = 0: CurrentY = 30
    Print "a line of text that is wide"
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click
End Sub
