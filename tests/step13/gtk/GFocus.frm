VERSION 5.00
Begin VB.GtkForm GFocus
   Caption = "The focus, GFocus"
   ClientHeight = 4200
   ClientLeft = 600
   ClientTop = 900
   ClientWidth = 6000
   StartUpPosition = 0
   Begin VB.GtkTextBox Text1
      Height = 420
      Left = 200
      TabIndex = 0
      Top = 200
      Width = 2400
   End
   Begin VB.GtkComboBox Combo2
      Height = 420
      Left = 200
      Style = 2
      TabIndex = 1
      Top = 800
      Width = 2400
   End
   Begin VB.GtkComboBox Combo0
      Left = 200
      TabIndex = 2
      Top = 1400
      Width = 2400
   End
   Begin VB.GtkDriveListBox Drive1
      Height = 420
      Left = 200
      TabIndex = 3
      Top = 2000
      Width = 2400
   End
   Begin VB.GtkCheckBox Check1
      Caption = "Chec&k"
      Height = 300
      Left = 3200
      TabIndex = 4
      Top = 200
      Width = 2400
   End
   Begin VB.GtkPictureBox Picture1
      Height = 1400
      Left = 200
      TabIndex = 5
      Top = 2600
      Width = 2600
      Begin VB.GtkCommandButton Command3
         Caption = "&Inside"
         Height = 420
         Left = 200
         TabIndex = 6
         Top = 100
         Width = 1600
      End
      Begin VB.GtkTextBox Text3
         Height = 420
         Left = 200
         TabIndex = 7
         Top = 700
         Width = 1600
      End
   End
   Begin VB.GtkTextBox Text2
      Height = 900
      Left = 3200
      MultiLine = -1
      TabIndex = 8
      Top = 2600
      Width = 2400
   End
   Begin VB.GtkCommandButton CmdOk
      Caption = "OK"
      Default = -1
      Height = 420
      Left = 3200
      TabIndex = 9
      Top = 800
      Width = 1500
   End
   Begin VB.GtkCommandButton CmdNo
      Cancel = -1
      Caption = "Cancel"
      Height = 420
      Left = 3200
      TabIndex = 10
      Top = 1400
      Width = 1500
   End
End
Attribute VB_Name = "GFocus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Refuses As Boolean

Private Sub Text1_GotFocus()
    Note "Text1 got"
End Sub
Private Sub Text1_LostFocus()
    Note "Text1 lost"
End Sub
Private Sub Combo2_GotFocus()
    Note "Combo2 got"
End Sub
Private Sub Combo2_LostFocus()
    Note "Combo2 lost"
End Sub
Private Sub Combo0_GotFocus()
    Note "Combo0 got"
End Sub
Private Sub Combo0_LostFocus()
    Note "Combo0 lost"
End Sub
Private Sub Drive1_GotFocus()
    Note "Drive1 got"
End Sub
Private Sub Drive1_LostFocus()
    Note "Drive1 lost"
End Sub
Private Sub Check1_GotFocus()
    Note "Check1 got"
End Sub
Private Sub Check1_LostFocus()
    Note "Check1 lost"
End Sub
Private Sub Picture1_GotFocus()
    Note "Picture1 got"
End Sub
Private Sub Picture1_LostFocus()
    Note "Picture1 lost"
End Sub
Private Sub Command3_GotFocus()
    Note "Command3 got"
End Sub
Private Sub Command3_LostFocus()
    Note "Command3 lost"
End Sub
Private Sub Text3_GotFocus()
    Note "Text3 got"
End Sub
Private Sub Text3_LostFocus()
    Note "Text3 lost"
End Sub
Private Sub Text2_GotFocus()
    Note "Text2 got"
End Sub
Private Sub Text2_LostFocus()
    Note "Text2 lost"
End Sub
Private Sub CmdOk_GotFocus()
    Note "CmdOk got"
End Sub
Private Sub CmdOk_LostFocus()
    Note "CmdOk lost"
End Sub
Private Sub CmdNo_GotFocus()
    Note "CmdNo got"
End Sub
Private Sub CmdNo_LostFocus()
    Note "CmdNo lost"
End Sub
Private Sub Text1_Validate(Cancel As Boolean)
    Note "Text1 Validate"
    Cancel = Refuses
End Sub
Private Sub Combo2_Validate(Cancel As Boolean)
    Note "Combo2 Validate"
    Cancel = Refuses
End Sub
Private Sub Combo0_Validate(Cancel As Boolean)
    Note "Combo0 Validate"
    Cancel = Refuses
End Sub
Private Sub Text2_Validate(Cancel As Boolean)
    Note "Text2 Validate"
    Cancel = Refuses
End Sub
Private Sub Text3_Validate(Cancel As Boolean)
    Note "Text3 Validate"
    Cancel = Refuses
End Sub
Private Sub Combo2_Click()
    Note "Combo2 Click"
End Sub
Private Sub Combo0_Click()
    Note "Combo0 Click"
End Sub
Private Sub Check1_Click()
    Note "Check1 Click"
End Sub
Private Sub Command3_Click()
    Note "Command3 Click"
End Sub
Private Sub CmdOk_Click()
    Note "CmdOk Click"
End Sub
Private Sub CmdNo_Click()
    Note "CmdNo Click"
End Sub
Private Sub Combo2_DropDown()
    Note "Combo2 DropDown"
End Sub
Private Sub Combo0_DropDown()
    Note "Combo0 DropDown"
End Sub
