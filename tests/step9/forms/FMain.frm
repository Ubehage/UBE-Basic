VERSION 5.00
Begin VB.Form FMain 
   Caption         =   "Main"
   ClientHeight    =   3000
   ClientLeft      =   1200
   ClientTop       =   1500
   ClientWidth     =   4800
   LinkTopic       =   "FMain"
   ScaleHeight     =   3000
   ScaleWidth      =   4800
   StartUpPosition =   0  'Manual
   Begin VB.CommandButton Command1 
      Caption         =   "One"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Two"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1440
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Text            =   "first"
      Top             =   600
      Width           =   2415
   End
   Begin VB.TextBox Text2 
      Height          =   855
      Left            =   2760
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Text            =   "second"
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080FFFF&
      Caption         =   "a label"
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   1200
      TabIndex        =   4
      Top             =   1680
      Width           =   2415
   End
End
Attribute VB_Name = "FMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Number As Long, NoClose As Boolean, NoLoad As Boolean, No As Boolean

Public Function Twice(ByVal N As Long) As Long
    Twice = N * 2
End Function

Private Sub Command1_Click()
    Ev "Command1.Click Value " & Command1.Value & Command1
End Sub

Private Sub Command2_Click()
    Ev "Command2.Click"
End Sub

Private Sub Form_Initialize()
    Ev Name0() & ".Initialize"
End Sub

Private Function Name0() As String
    Name0 = "FMain"
End Function

Private Sub Form_Load()
    Ev "FMain.Load"
    Number = Number + 1
    If NoLoad Then Unload Me
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Ev "FMain.QueryUnload " & UnloadMode
End Sub

Private Sub Form_Terminate()
    Ev "FMain.Terminate"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Ev "FMain.Unload"
    Cancel = NoClose
End Sub

Private Sub Label1_Change()
    Ev "Label1.Change " & Label1
End Sub

Private Sub Text1_Change()
    Ev "Text1.Change " & Text1
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    Ev "Text1.KeyPress " & KeyAscii
    If KeyAscii = 65 Then KeyAscii = 66
End Sub

Private Sub Text1_Validate(Cancel As Boolean)
    Ev "Text1.Validate"
    Cancel = No
End Sub
