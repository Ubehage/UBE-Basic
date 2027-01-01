VERSION 5.00
Begin VB.GtkForm GChange
   Caption = "Changes of GTK"
   ClientHeight = 4200
   ClientLeft = 600
   ClientTop = 900
   ClientWidth = 6000
   StartUpPosition = 0
   Begin VB.GtkTextBox Text1
      Height = 420
      Left = 200
      TabIndex = 0
      Text = "one line"
      Top = 200
      Width = 2400
   End
   Begin VB.GtkTextBox Text2
      Height = 900
      Left = 200
      MaxLength = 5
      MultiLine = -1
      TabIndex = 1
      Top = 800
      Width = 2400
   End
   Begin VB.GtkLabel Label1
      AutoSize = -1
      Caption = "A label of its own size"
      Height = 300
      Left = 3000
      Top = 200
      Width = 300
   End
   Begin VB.GtkPictureBox Picture1
      AutoRedraw = -1
      Height = 1200
      Left = 200
      Top = 2000
      Width = 2400
   End
   Begin VB.GtkPictureBox Picture2
      BackColor = 255
      Height = 1200
      Left = 3000
      Top = 2000
      Width = 1200
   End
   Begin VB.GtkShape Shape1
      Height = 800
      Left = 4500
      Shape = 3
      Top = 2000
      Width = 1200
   End
   Begin VB.GtkCommandButton Command1
      Caption = "A button"
      Height = 420
      Left = 3000
      TabIndex = 2
      Top = 1000
      Width = 1600
   End
   Begin VB.GtkTimer Timer1
      Enabled = 0
      Interval = 1
      Left = 5400
      Top = 200
   End
End
Attribute VB_Name = "GChange"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Timer1_Timer()
    Ticks = Ticks + 1
End Sub
Private Sub GtkForm_Paint()
    Paints = Paints + 1
    CurrentX = 200: CurrentY = 3500
    Print "printed by Paint"
End Sub
Private Sub GtkForm_Resize()
    Dim a As LongLong
    Resizes = Resizes + 1
    Command1.Top = ScaleHeight - 800
    If Not Loops Then Exit Sub
    Loops = False
    a = Frames()
    Turn 0.5
    LoopFrames = Frames() - a
End Sub
