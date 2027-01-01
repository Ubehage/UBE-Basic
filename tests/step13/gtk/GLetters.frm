VERSION 5.00
Begin VB.GtkForm GLetters
   Caption = "Underlined letters"
   ClientHeight = 4200
   ClientLeft = 600
   ClientTop = 900
   ClientWidth = 4200
   StartUpPosition = 0
   Begin VB.GtkTextBox Text1
      Height = 420
      Left = 200
      TabIndex = 0
      Top = 200
      Width = 3800
   End
   Begin VB.GtkCommandButton Command1
      Caption = "&Push"
      Height = 420
      Left = 200
      TabIndex = 1
      Top = 800
      Width = 1800
   End
   Begin VB.GtkCheckBox Check1
      Caption = "&Check"
      Height = 420
      Left = 2200
      TabIndex = 2
      Top = 800
      Width = 1800
   End
   Begin VB.GtkOptionButton Option1
      Caption = "&Option"
      Height = 420
      Left = 200
      TabIndex = 3
      Top = 1400
      Width = 1800
   End
   Begin VB.GtkLabel Label1
      Caption = "&Label"
      Height = 300
      Left = 2200
      TabIndex = 4
      Top = 1460
      Width = 700
   End
   Begin VB.GtkTextBox Text2
      Height = 420
      Left = 3000
      TabIndex = 5
      Top = 1400
      Width = 1000
   End
   Begin VB.GtkFrame Frame1
      Caption = "&Frame"
      Height = 1100
      Left = 200
      TabIndex = 6
      Top = 2000
      Width = 3800
      Begin VB.GtkTextBox Text3
         Height = 420
         Left = 200
         TabIndex = 7
         Top = 400
         Width = 3000
      End
   End
   Begin VB.GtkCommandButton Same1
      Caption = "&Same"
      Height = 420
      Left = 200
      TabIndex = 8
      Top = 3300
      Width = 1800
   End
   Begin VB.GtkCommandButton Same2
      Caption = "&Same too"
      Height = 420
      Left = 2200
      TabIndex = 9
      Top = 3300
      Width = 1800
   End
End
Attribute VB_Name = "GLetters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Refuses As Boolean

Private Sub Text1_Validate(Cancel As Boolean)
    Say "Text1 Validate"
    Cancel = Refuses
End Sub
Private Sub Text1_LostFocus()
    Say "Text1 LostFocus"
End Sub
Private Sub Command1_GotFocus()
    Say "Command1 GotFocus"
End Sub
Private Sub Command1_Click()
    Say "Command1 Click"
End Sub
Private Sub Check1_GotFocus()
    Say "Check1 GotFocus"
End Sub
Private Sub Check1_Click()
    Say "Check1 Click " & Check1.Value
End Sub
Private Sub Option1_GotFocus()
    Say "Option1 GotFocus"
End Sub
Private Sub Option1_Click()
    Say "Option1 Click"
End Sub
Private Sub Text2_GotFocus()
    Say "Text2 GotFocus"
End Sub
Private Sub Text3_GotFocus()
    Say "Text3 GotFocus"
End Sub
Private Sub Same1_Click()
    Say "Same1 Click"
End Sub
Private Sub Same2_Click()
    Say "Same2 Click"
End Sub
