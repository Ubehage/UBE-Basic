VERSION 5.00
Begin VB.GtkForm GWaits
   Caption = "Waits of GTK"
   ClientHeight = 3000
   ClientLeft = 600
   ClientTop = 600
   ClientWidth = 5000
   ScaleHeight = 3000
   ScaleWidth = 5000
   StartUpPosition = 0
   Begin VB.GtkLabel Label1
      Caption = "0"
      Height = 400
      Left = 200
      Top = 200
      Width = 4000
   End
   Begin VB.GtkCommandButton Command1
      Caption = "Push"
      Height = 500
      Left = 200
      Top = 800
      Width = 1500
   End
   Begin VB.GtkTextBox Text1
      Height = 500
      Left = 2200
      Top = 800
      Width = 1500
   End
   Begin VB.GtkHScrollBar HScroll1
      Height = 300
      LargeChange = 10
      Left = 200
      Max = 100
      Top = 1800
      Width = 4000
   End
End
Attribute VB_Name = "GWaits"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub GtkForm_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Measure "down"
End Sub
Private Sub GtkForm_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Measure "move" & Button
End Sub
Private Sub GtkForm_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Measure "up"
End Sub
Private Sub Command1_Click()
    Measure "click"
End Sub
Private Sub Command1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Measure "bmove" & Button
End Sub
Private Sub Text1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Measure "tmove" & Button
End Sub
Private Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
    Measure "key"
End Sub
Private Sub Text1_Change()
    Measure "change"
End Sub
Private Sub HScroll1_Scroll()
    Measure "scroll"
End Sub
Private Sub HScroll1_Change()
    Measure "schange"
End Sub
