VERSION 5.00
Begin VB.GtkForm GTyping
   Caption         =   "Typing into GTK"
   ClientHeight    =   3600
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   6000
   BeginProperty Font 
      Name            =   "Sans"
      Size            =   16
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   -1  'True
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H000000FF&
   Begin VB.GtkTextBox Text1
      Height          =   420
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2400
   End
   Begin VB.GtkComboBox Combo1
      Height          =   420
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Width           =   2400
   End
   Begin VB.GtkTextBox Text2
      Height          =   900
      Left            =   3000
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   240
      Width           =   2700
   End
   Begin VB.GtkFrame Frame1
      Caption         =   "A frame in green"
      ForeColor       =   &H00008000&
      Height          =   1500
      Left            =   240
      TabIndex        =   3
      Top             =   1560
      Width           =   2700
      Begin VB.GtkLabel Label1
         Caption         =   "Plain, as the theme has it"
         Height          =   300
         Left            =   120
         Top             =   480
         Width           =   2400
      End
      Begin VB.GtkCheckBox Check1
         Caption         =   "Plain too"
         Height          =   300
         Left            =   120
         TabIndex        =   4
         Top             =   960
         Width           =   2400
      End
   End
End
Attribute VB_Name = "GTyping"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub GtkForm_Deactivate()
    Tell "GTyping Deactivate"
End Sub

Private Sub Text1_LostFocus()
    Tell "Text1 LostFocus"
End Sub

Private Sub Text1_GotFocus()
    Tell "Text1 GotFocus"
End Sub

Private Sub GtkForm_Paint()
    CurrentX = 3200: CurrentY = 1700
    Print "Red, large"
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    Tell "Text1 KeyPress " & KeyAscii
    KeyAscii = AscW(UCase$(ChrW$(KeyAscii)))
End Sub

Private Sub Text1_Change()
    Tell "Text1 Change " & Codes(Text1.Text)
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    Tell "Text2 KeyPress " & KeyAscii
End Sub

Private Sub Text2_Change()
    Tell "Text2 Change " & Codes(Text2.Text)
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 48 And KeyAscii <= 57 Then KeyAscii = 0 Else KeyAscii = AscW(UCase$(ChrW$(KeyAscii)))
End Sub

Private Sub Combo1_Change()
    Tell "Combo1 Change " & Combo1.Text
End Sub
