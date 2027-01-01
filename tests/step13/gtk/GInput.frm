VERSION 5.00
Begin VB.GtkForm GInput
   Caption = "Input methods and GTK"
   ClientHeight = 3000
   ClientLeft = 1500
   ClientTop = 1500
   ClientWidth = 6000
   KeyPreview = -1
   StartUpPosition = 0
   Begin VB.GtkTextBox Text1
      Height = 420
      Left = 240
      TabIndex = 0
      Top = 240
      Width = 2400
   End
   Begin VB.GtkTextBox Text2
      Height = 900
      Left = 240
      MultiLine = -1
      TabIndex = 1
      Top = 900
      Width = 2400
   End
   Begin VB.GtkComboBox Combo1
      Height = 420
      Left = 3000
      TabIndex = 2
      Top = 240
      Width = 2400
   End
   Begin VB.GtkCommandButton Command1
      Caption = "OK"
      Default = -1
      Height = 420
      Left = 3000
      TabIndex = 3
      Top = 900
      Width = 1200
   End
End
Attribute VB_Name = "GInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    Say "Command1 Click"
End Sub

Private Sub GtkForm_KeyPress(KeyAscii As Integer)
    If Sees Then Say "GInput KeyPress " & KeyAscii
End Sub

Private Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 229 Then Say "Text1 KeyDown 229"
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    Say "Text1 KeyPress " & KeyAscii
    If KeyAscii = Asc("x") Then KeyAscii = 0
    If KeyAscii = Asc("q") Then KeyAscii = 26085
End Sub

Private Sub Text1_Change()
    Say "Text1 Change " & Codes(Text1.Text)
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    Say "Text2 KeyPress " & KeyAscii
    If KeyAscii = Asc("x") Then KeyAscii = 0
    If KeyAscii = Asc("q") Then KeyAscii = 13
End Sub

Private Sub Text2_Change()
    Say "Text2 Change " & Codes(Text2.Text)
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    Say "Combo1 KeyPress " & KeyAscii
    If KeyAscii = Asc("x") Then KeyAscii = 0
    If KeyAscii = Asc("q") Then KeyAscii = 26085
End Sub

Private Sub Combo1_Change()
    Say "Combo1 Change " & Codes(Combo1.Text)
End Sub
