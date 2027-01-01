VERSION 5.00
Begin VB.Form FMain
   Caption = "P23 monkey"
   ClientWidth = 5400
   ClientHeight = 3600
   StartUpPosition = 0
   ClientLeft = 300
   ClientTop = 600
   Begin VB.CommandButton cmdA
      Left = 120
      Top = 120
      Width = 1500
      Height = 450
      TabIndex = 0
      Caption = "Hit"
   End
   Begin VB.TextBox txtA
      Left = 120
      Top = 720
      Width = 3000
      Height = 330
      TabIndex = 1
      Text = ""
   End
   Begin VB.PictureBox picA
      Left = 120
      Top = 1200
      Width = 3000
      Height = 1500
      TabIndex = 2
      AutoRedraw = -1
   End
   Begin VB.Timer tmrA
      Left = 0
      Top = 0
      Interval = 20
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub cmdA_Click()
    Pressed = False
    AtomicAdd Clicks, 1: txtA.Text = "clicked": DoEvents
End Sub
Private Sub cmdA_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Released
    WatchButton cmdA.hWnd
    Downs = Downs + 1: Pressed = True: PressTaken = AtomicAdd(Taken, 0)
End Sub
Private Sub cmdA_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ups = Ups + 1
End Sub
Private Sub tmrA_Timer()
    picA.Line (Rnd * 3000, Rnd * 1500)-(Rnd * 3000, Rnd * 1500), QBColor(Int(Rnd * 16))
    DoEvents
End Sub
