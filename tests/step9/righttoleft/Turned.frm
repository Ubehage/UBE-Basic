VERSION 5.00
Begin VB.Form Turned 
   Caption         =   "Title of Turned"
   ClientHeight    =   6000
   ClientLeft      =   600
   ClientTop       =   1000
   ClientWidth     =   9000
   RightToLeft     =   -1  'True
   ScaleHeight     =   6000
   ScaleWidth      =   9000
   Begin VB.TextBox T1 
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      TabIndex        =   0
      Text            =   "text one."
      Top             =   120
      Width           =   2000
   End
   Begin VB.TextBox T2 
      Height          =   900
      Left            =   120
      MultiLine       =   -1  'True
      RightToLeft     =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   1
      Text            =   "many lines of text"
      Top             =   510
      Width           =   2000
   End
   Begin VB.TextBox T3 
      Alignment       =   1  'Right Justify
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      TabIndex        =   2
      Text            =   "right."
      Top             =   1500
      Width           =   2000
   End
   Begin VB.TextBox T4 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      TabIndex        =   3
      Text            =   "center."
      Top             =   1890
      Width           =   2000
   End
   Begin VB.Label L1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "label one."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      Top             =   2280
      Width           =   2000
   End
   Begin VB.Label L2 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      Caption         =   "label right."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      Top             =   2670
      Width           =   2000
   End
   Begin VB.Label L3 
      AutoSize        =   -1  'True
      Caption         =   "label auto."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      Top             =   3060
      Width           =   2000
   End
   Begin VB.CommandButton C1 
      Caption         =   "button 1."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      TabIndex        =   4
      Top             =   3450
      Width           =   2000
   End
   Begin VB.CheckBox K1 
      Caption         =   "check 1."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      TabIndex        =   5
      Top             =   3840
      Width           =   2000
   End
   Begin VB.CheckBox K2 
      Alignment       =   1  'Right Justify
      Caption         =   "check right."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      TabIndex        =   6
      Top             =   4230
      Width           =   2000
   End
   Begin VB.CheckBox K3 
      Caption         =   "graphic."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4620
      Width           =   2000
   End
   Begin VB.OptionButton O1 
      Caption         =   "option 1."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      TabIndex        =   8
      Top             =   5010
      Width           =   2000
   End
   Begin VB.OptionButton O2 
      Alignment       =   1  'Right Justify
      Caption         =   "option right."
      Height          =   300
      Left            =   120
      RightToLeft     =   -1  'True
      TabIndex        =   9
      Top             =   5400
      Width           =   2000
   End
   Begin VB.Frame F1 
      Caption         =   "frame 1."
      Height          =   600
      Left            =   2320
      RightToLeft     =   -1  'True
      TabIndex        =   10
      Top             =   120
      Width           =   2000
   End
   Begin VB.ListBox B1 
      Height          =   800
      Left            =   2320
      RightToLeft     =   -1  'True
      TabIndex        =   11
      Top             =   810
      Width           =   2000
   End
   Begin VB.ListBox B2 
      Columns         =   2
      Height          =   800
      Left            =   2320
      RightToLeft     =   -1  'True
      TabIndex        =   12
      Top             =   1700
      Width           =   2000
   End
   Begin VB.ListBox B3 
      Height          =   800
      Left            =   2320
      RightToLeft     =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   13
      Top             =   2590
      Width           =   2000
   End
   Begin VB.ComboBox M1 
      Height          =   315
      Left            =   2320
      RightToLeft     =   -1  'True
      TabIndex        =   14
      Text            =   "combo."
      Top             =   3480
      Width           =   2000
   End
   Begin VB.ComboBox M2 
      Height          =   315
      Left            =   2320
      RightToLeft     =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   3885
      Width           =   2000
   End
   Begin VB.ComboBox M3 
      Height          =   800
      Left            =   2320
      RightToLeft     =   -1  'True
      Style           =   1  'Simple Combo
      TabIndex        =   16
      Text            =   "simple."
      Top             =   4290
      Width           =   2000
   End
   Begin VB.HScrollBar H1 
      RightToLeft     =   -1  'True
      Height          =   255
      Left            =   2320
      TabIndex        =   17
      Top             =   5180
      Value           =   5000
      Width           =   2000
   End
   Begin VB.VScrollBar V1 
      RightToLeft     =   -1  'True
      Height          =   700
      Left            =   4520
      TabIndex        =   18
      Top             =   120
      Value           =   5000
      Width           =   255
   End
   Begin VB.PictureBox P1 
      Height          =   700
      Left            =   4520
      RightToLeft     =   -1  'True
      TabIndex        =   19
      Top             =   910
      Width           =   2000
   End
   Begin VB.Menu mFile 
      Caption         =   "&File"
      Begin VB.Menu mOpen 
         Caption         =   "&Open (1)"
         Shortcut        =   ^O
      End
   End
   Begin VB.Menu mEdit 
      Caption         =   "Edit"
   End
End
Attribute VB_Name = "Turned"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim i As Long
    For i = 1 To 12
        B1.AddItem "item " & i & ".": B2.AddItem "item " & i & ".": B3.AddItem "item " & i & "."
        M1.AddItem "item " & i & ".": M2.AddItem "item " & i & ".": M3.AddItem "item " & i & "."
    Next
    M2.ListIndex = 1: B1.ListIndex = 1: B3.Selected(2) = True
    P1.AutoRedraw = True: P1.Print "printed.": P1.Print "two (2)."
    Me.AutoRedraw = True: CurrentX = 7000: CurrentY = 5600: Print "on form (3)."
End Sub
