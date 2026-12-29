VERSION 5.00
Begin VB.UserControl NameBox
   ClientHeight = 600
   ClientLeft = 0
   ClientTop = 0
   ClientWidth = 1500
   ScaleHeight = 600
   ScaleWidth = 1500
   Begin VB.TextBox BackColor
      Height = 285
      Left = 0
      TabIndex = 0
      Text = "box BackColor"
      Top = 0
      Width = 1500
   End
   Begin VB.Label Own
      Caption = "a label"
      Height = 255
      Left = 0
      TabIndex = 1
      Top = 330
      Width = 1500
   End
End
Attribute VB_Name = "NameBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' The same in a UserControl: BackColor is UserControl.BackColor.

Public Function Report() As String
    BackColor = vbYellow
    Report = TypeName(BackColor) & " " & (UserControl.BackColor = vbYellow) & " " & UserControl.Controls("BackColor").Text & " " & Own.Caption
    UserControl.Controls("BackColor").Text = "new"
End Function

Private Sub BackColor_Change()
    Own.Caption = "changed"
End Sub

Public Property Get Changed() As String
    Changed = Own.Caption
End Property
