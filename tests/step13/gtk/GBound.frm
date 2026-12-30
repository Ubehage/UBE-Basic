VERSION 5.00
Begin VB.GtkForm GBound
   Caption         =   "Fields, and dragging"
   ClientHeight    =   3600
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   7500
   Begin VB.GtkTextBox Text1
      DataField       =   "Name"
      Height          =   420
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2100
   End
   Begin VB.GtkTextBox Points
      DataField       =   "Points"
      Height          =   420
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   780
      Width           =   2100
   End
   Begin VB.GtkCheckBox Check1
      Caption         =   "Active"
      DataField       =   "Active"
      Height          =   360
      Left            =   240
      TabIndex        =   2
      Top             =   1320
      Width           =   2100
   End
   Begin VB.GtkLabel Label1
      BorderStyle     =   1  'Fixed Single
      DataField       =   "Name"
      Height          =   360
      Left            =   240
      Top             =   1800
      Width           =   2100
   End
   Begin VB.GtkComboBox Combo1
      DataField       =   "Name"
      Height          =   420
      Left            =   240
      TabIndex        =   3
      Top             =   2280
      Width           =   2100
   End
   Begin VB.GtkListBox List1
      DataField       =   "Name"
      Height          =   2460
      Left            =   2580
      TabIndex        =   4
      Top             =   240
      Width           =   2100
   End
   Begin VB.GtkCommandButton Command1
      Caption         =   "Drag me"
      DragMode        =   1  'Automatic
      Height          =   600
      Left            =   5000
      TabIndex        =   5
      Top             =   240
      Width           =   2100
   End
   Begin VB.GtkPictureBox Picture1
      BackColor       =   &H00C0FFC0&
      Height          =   1200
      Left            =   5000
      TabIndex        =   6
      Top             =   1200
      Width           =   2100
   End
End
Attribute VB_Name = "GBound"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub Command1_Click()
    Tell "Command1 Click"
End Sub

Private Sub Command1_DragOver(Source As GtkControl, X As Single, Y As Single, State As Integer)
    Tell "Command1 DragOver " & Source.Name & " " & State
End Sub

Private Sub GtkForm_DragOver(Source As GtkControl, X As Single, Y As Single, State As Integer)
    Tell "GBound DragOver " & Source.Name & " " & State
End Sub

Private Sub GtkForm_DragDrop(Source As GtkControl, X As Single, Y As Single)
    Tell "GBound DragDrop " & Source.Name & " " & (Abs(X - 6000) < 60) & " " & (Abs(Y - 3000) < 60)
End Sub

Private Sub Picture1_DragOver(Source As GtkControl, X As Single, Y As Single, State As Integer)
    Tell "Picture1 DragOver " & Source.Name & " " & State
End Sub

Private Sub Picture1_DragDrop(Source As GtkControl, X As Single, Y As Single)
    Tell "Picture1 DragDrop " & Source.Name & " " & (Abs(X - 1000) < 60) & " " & (Abs(Y - 600) < 60)
End Sub

Private Sub Picture1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Picture1 MouseDown"
    Picture1.Drag
End Sub

Private Sub Picture1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Picture1 MouseUp"
End Sub
