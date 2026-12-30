VERSION 5.00
Begin VB.GtkForm GMain
   Caption         =   "Controls of GTK"
   ClientHeight    =   4800
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   6600
   Begin VB.GtkTimer Timer1
      Enabled         =   0   'False
      Interval        =   50
      Left            =   6000
      Top             =   4200
   End
   Begin VB.GtkFrame Frame1
      Caption         =   "Si&ze"
      Height          =   1695
      Left            =   3600
      TabIndex        =   7
      Top             =   840
      Width           =   2775
      Begin VB.GtkOptionButton Option1
         Caption         =   "&Small"
         Height          =   315
         Index           =   0
         Left            =   180
         TabIndex        =   8
         Top             =   360
         Width           =   2295
      End
      Begin VB.GtkOptionButton Option1
         Caption         =   "&Large"
         Height          =   315
         Index           =   1
         Left            =   180
         TabIndex        =   9
         Top             =   780
         Value           =   -1  'True
         Width           =   2295
      End
   End
   Begin VB.GtkCheckBox Check2
      Caption         =   "&Down"
      Height          =   420
      Left            =   1920
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2640
      Width           =   1335
   End
   Begin VB.GtkCheckBox Check1
      Caption         =   "&Bold"
      Height          =   315
      Left            =   240
      TabIndex        =   5
      Top             =   2700
      Width           =   1455
   End
   Begin VB.GtkCommandButton Command2
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   420
      Left            =   5040
      TabIndex        =   4
      Top             =   3240
      Width           =   1335
   End
   Begin VB.GtkCommandButton Command1
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   420
      Left            =   3600
      TabIndex        =   3
      Top             =   3240
      Width           =   1335
   End
   Begin VB.GtkTextBox Text2
      Height          =   1335
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Text            =   "First line"
      Top             =   1200
      Width           =   3015
   End
   Begin VB.GtkTextBox Text1
      Height          =   420
      Left            =   1080
      TabIndex        =   1
      Text            =   "Ann"
      Top             =   240
      Width           =   2175
   End
   Begin VB.GtkLabel Label3
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Colors and a font"
      BeginProperty Font
         Name            =   "Sans"
         Size            =   14
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   495
      Left            =   240
      TabIndex        =   11
      Top             =   3840
      Width           =   6135
   End
   Begin VB.GtkLabel Label2
      AutoSize        =   -1  'True
      Caption         =   "Note:"
      Height          =   195
      Left            =   240
      TabIndex        =   10
      Top             =   840
      Width           =   390
   End
   Begin VB.GtkLabel Label1
      Caption         =   "&Name:"
      Height          =   315
      Left            =   240
      TabIndex        =   0
      Top             =   300
      Width           =   735
   End
End
Attribute VB_Name = "GMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Refuses As Boolean
Public Ticks As Long
Public IsActive As Boolean

Private Sub GtkForm_Load()
    Tell "Load " & Text1.Text & " " & Option1(1).Value & " " & Controls.Count
End Sub

Private Sub GtkForm_Activate()
    Tell "Activate"
    IsActive = True
End Sub

Private Sub GtkForm_Resize()
    Tell "Resize " & ScaleWidth & " " & ScaleHeight
End Sub

Private Sub GtkForm_KeyDown(KeyCode As Integer, Shift As Integer)
    Tell "Form KeyDown " & KeyCode & " " & Shift
End Sub

Private Sub GtkForm_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Form MouseDown " & Button
End Sub

Private Sub GtkForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Tell "QueryUnload " & UnloadMode
    Cancel = Refuses
End Sub

Private Sub GtkForm_Unload(Cancel As Integer)
    Tell "Unload"
End Sub

Private Sub Text1_Change()
    Tell "Text1 Change " & Text1.Text
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    Tell "Text1 KeyPress " & KeyAscii
    If KeyAscii = 120 Then KeyAscii = 0
    If KeyAscii = 97 Then KeyAscii = 65
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 112 Then Tell "Text1 KeyUp F1"
End Sub

Private Sub Text1_GotFocus()
    Tell "Text1 GotFocus"
End Sub

Private Sub Text1_LostFocus()
    Tell "Text1 LostFocus"
End Sub

Private Sub Text1_Validate(Cancel As Boolean)
    Tell "Text1 Validate"
    Cancel = Text1.Text = "no"
End Sub

Private Sub Text2_Change()
    Tell "Text2 Change " & Len(Text2.Text)
End Sub

Private Sub Text2_GotFocus()
    Tell "Text2 GotFocus"
End Sub

Private Sub Command1_Click()
    Tell "Command1 Click"
End Sub

Private Sub Command1_GotFocus()
    Tell "Command1 GotFocus"
End Sub

Private Sub Command2_Click()
    Tell "Command2 Click"
End Sub

Private Sub Check1_Click()
    Tell "Check1 Click " & Check1.Value
End Sub

Private Sub Check2_Click()
    Tell "Check2 Click " & Check2.Value
End Sub

Private Sub Option1_Click(Index As Integer)
    Tell "Option1 Click " & Index & " " & Option1(0).Value & " " & Option1(1).Value
End Sub

Private Sub Label2_Click()
    Tell "Label2 Click"
End Sub

Private Sub Timer1_Timer()
    Ticks = Ticks + 1
End Sub
