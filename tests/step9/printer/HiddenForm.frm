VERSION 5.00
Begin VB.Form HiddenForm 
   BackColor       =   &H00C0FFFF&
   Caption         =   "Hidden"
   ClientHeight    =   5400
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   7200
   ScaleHeight     =   5400
   ScaleWidth      =   7200
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFC0&
      Height          =   1935
      Left            =   240
      ScaleHeight     =   1875
      ScaleWidth      =   3075
      TabIndex        =   0
      Top             =   240
      Width           =   3135
      Begin VB.CommandButton Command1 
         Caption         =   "In the picture"
         Height          =   375
         Left            =   1560
         TabIndex        =   1
         Top             =   1320
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame"
      Height          =   1935
      Left            =   3600
      TabIndex        =   2
      Top             =   240
      Width           =   3375
      Begin VB.OptionButton Option1 
         Caption         =   "First"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Checked"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   720
         Value           =   1  'Checked
         Width           =   1215
      End
      Begin VB.Label Label1 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "In the frame"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   1200
         Width           =   1455
      End
   End
   Begin VB.ListBox List1 
      Height          =   1230
      Left            =   240
      TabIndex        =   6
      Top             =   2400
      Width           =   2055
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   2520
      TabIndex        =   7
      Text            =   "Combo"
      Top             =   2400
      Width           =   2055
   End
   Begin VB.TextBox Text1 
      Height          =   855
      Left            =   2520
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Top             =   3000
      Width           =   2055
   End
   Begin VB.HScrollBar HScroll1 
      Height          =   255
      Left            =   240
      Max             =   10
      TabIndex        =   9
      Top             =   3960
      Value           =   5
      Width           =   2055
   End
   Begin VB.TextBox NotShown 
      Height          =   375
      Left            =   4920
      TabIndex        =   10
      Text            =   "This box is not visible"
      Top             =   3960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      Height          =   735
      Left            =   4920
      Shape           =   2  'Oval
      Top             =   2520
      Width           =   1575
   End
End
Attribute VB_Name = "HiddenForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim i As Integer
    For i = 1 To 9: List1.AddItem "Item " & i: Next
    List1.ListIndex = 2
    Text1.Text = "Two" & vbCrLf & "lines"
End Sub

Private Sub Form_Paint()
    Line (4920, 3480)-(6900, 3780), vbBlue, B
    CurrentX = 4980: CurrentY = 3520
    Print "Painted"
End Sub

Private Sub Picture1_Paint()
    Picture1.PaintPicture LoadPicture("shape.wmf"), 60, 60, 1200, 1200
    Picture1.PaintPicture LoadPicture("shape.emf"), 1500, 60, 1200, 1200
    Picture1.Circle (700, 1500), 250, vbRed
End Sub
