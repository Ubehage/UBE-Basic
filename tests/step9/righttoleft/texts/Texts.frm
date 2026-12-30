VERSION 5.00
Begin VB.Form Texts 
   Caption         =   "Texts"
   ClientHeight    =   4860
   ClientLeft      =   900
   ClientTop       =   1200
   ClientWidth     =   6000
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   RightToLeft     =   -1  'True
   ScaleHeight     =   4860
   ScaleWidth      =   6000
   StartUpPosition =   0  'Manual
   Begin VB.TextBox T 
      Height          =   330
      Left            =   120
      Index           =   0
      RightToLeft     =   -1  'True
      Top             =   120
      Width           =   3000
   End
   Begin VB.TextBox T 
      Height          =   330
      Left            =   120
      Alignment       =   1  'Right Justify
      Index           =   1
      RightToLeft     =   -1  'True
      Top             =   540
      Width           =   3000
   End
   Begin VB.TextBox T 
      Height          =   330
      Left            =   120
      Index           =   2
      Top             =   960
      Width           =   3000
   End
   Begin VB.TextBox T 
      Height          =   330
      Left            =   120
      Alignment       =   1  'Right Justify
      Index           =   3
      RightToLeft     =   -1  'True
      Top             =   1380
      Width           =   3000
   End
   Begin VB.TextBox T 
      Height          =   330
      Left            =   120
      Index           =   4
      RightToLeft     =   -1  'True
      Top             =   1800
      Width           =   1100
   End
   Begin VB.TextBox T 
      Height          =   1300
      Left            =   120
      Alignment       =   1  'Right Justify
      Index           =   5
      MultiLine       =   -1  'True
      RightToLeft     =   -1  'True
      ScrollBars      =   2  'Vertical
      Top             =   2220
      Width           =   3000
   End
   Begin VB.Label La 
      Height          =   255
      Left            =   120
      Alignment       =   1  'Right Justify
      BorderStyle     =   1
      RightToLeft     =   -1  'True
      Top             =   3640
      Width           =   3000
   End
   Begin VB.CheckBox Ch 
      Height          =   255
      Left            =   120
      RightToLeft     =   -1  'True
      Value           =   1
      Top             =   4000
      Width           =   3000
   End
   Begin VB.OptionButton Op 
      Height          =   255
      Left            =   120
      Alignment       =   1  'Right Justify
      RightToLeft     =   -1  'True
      Top             =   4320
      Width           =   3000
   End
   Begin VB.ListBox Li 
      Height          =   1035
      Left            =   3400
      RightToLeft     =   -1  'True
      Top             =   120
      Width           =   2400
   End
   Begin VB.ListBox Lc 
      Height          =   1035
      Left            =   3400
      Columns         =   2
      RightToLeft     =   -1  'True
      Top             =   1300
      Width           =   2400
   End
   Begin VB.ListBox Lt 
      Height          =   840
      Left            =   3400
      RightToLeft     =   -1  'True
      Top             =   2480
      Width           =   2400
   End
   Begin VB.ComboBox Co 
      Height          =   315
      Left            =   3400
      RightToLeft     =   -1  'True
      Top             =   3460
      Width           =   2400
   End
   Begin VB.ComboBox Cd 
      Height          =   315
      Left            =   3400
      RightToLeft     =   -1  'True
      Style           =   2  'Dropdown List
      Top             =   3900
      Width           =   2400
   End
   Begin VB.Frame Fr 
      Height          =   500
      Left            =   3400
      RightToLeft     =   -1  'True
      Top             =   4260
      Width           =   2400
   End
End
Attribute VB_Name = "Texts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim h As String, a As String, i As Long, c As Object
    h = ChrW(&H5E9) & ChrW(&H5DC) & ChrW(&H5D5) & ChrW(&H5DD)
    a = ChrW(&H633) & ChrW(&H644) & ChrW(&H627) & ChrW(&H645)
    For Each c In Controls
        Set c.Font = Font
    Next
    T(0).Text = h & " abc 12."
    T(1).Text = "abc " & h & " (12)."
    T(2).Text = h & " abc 12."
    T(3).Text = a & " 12 abc."
    T(4).Text = h & " a text that is too wide " & h
    T(5).Text = h & " (1)." & vbCrLf & "Latin text." & vbCrLf & h & vbTab & "12" & vbTab & "ab" & vbCrLf & "ab " & h & " cd " & h & " ef " & h & " gh"
    La.Caption = h & " &Label (3)."
    Ch.Caption = h & " &Check (1)."
    Op.Caption = "&" & h & " 2."
    Fr.Caption = "Frame " & h & "."
    For i = 1 To 7
        Li.AddItem Choose(i, "item " & i & ".", h & " " & i & ".", a & " (" & i & ")", "a " & h, "x", "y", "z")
        Lc.AddItem Choose(1 + i Mod 2, "it" & i & ".", h & i)
        Co.AddItem h & " " & i & "."
        Cd.AddItem h & " " & i & "."
    Next
    Lt.AddItem h & vbTab & "ab" & vbTab & "c."
    Lt.AddItem "abc" & vbTab & h & vbTab & "2."
    Lt.AddItem "one."
    Li.ListIndex = 1: Lc.ListIndex = 1: Lt.ListIndex = 1: Cd.ListIndex = 1
    Co.Text = h & " text."
End Sub
