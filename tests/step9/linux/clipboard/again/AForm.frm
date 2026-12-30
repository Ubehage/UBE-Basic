VERSION 5.00
Begin VB.Form AForm
   Caption         =   "Again"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   StartUpPosition =   0  'Manual
   Begin VB.Label Lab
      BackColor       =   &H0080FFFF&
      Caption         =   "drag or drop"
      Height          =   2400
      Left            =   300
      OLEDropMode     =   1
      Top             =   300
      Width           =   3900
   End
End
Attribute VB_Name = "AForm"
Attribute VB_PredeclaredId = True
Option Explicit
Private mTurn As Long

Private Sub Form_Load()
    Me.Move CLng(Word(1)) * Screen.TwipsPerPixelX, 60 * Screen.TwipsPerPixelY
End Sub

Private Sub Lab_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Word(2) = "target" Then Exit Sub
    For mTurn = 1 To 2: Lab.OLEDrag: Next
End Sub

Private Sub Lab_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
    Data.SetData "text " & mTurn
    AllowedEffects = vbDropEffectCopy
End Sub

Private Sub Lab_OLECompleteDrag(Effect As Long)
    Say "complete " & Effect
End Sub

Private Sub Lab_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim s As String
    On Error Resume Next
    s = Data.GetData(vbCFText)
    Say "[" & s & "] error " & Err.Number
    Lab.Caption = Lab.Caption & vbCrLf & s
End Sub
