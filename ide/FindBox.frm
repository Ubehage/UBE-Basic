VERSION 5.00
Begin VB.Form FindBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Find"
   ClientHeight    =   3510
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7050
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3510
   ScaleWidth      =   7050
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label1
      Caption         =   "Find &What:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   225
      Width           =   1260
   End
   Begin VB.TextBox WhatText
      Height          =   345
      Left            =   1500
      TabIndex        =   1
      Top             =   180
      Width           =   5370
   End
   Begin VB.Label Label2
      Caption         =   "Replace Wit&h:"
      Height          =   240
      Left            =   180
      TabIndex        =   2
      Top             =   675
      Width           =   1260
   End
   Begin VB.TextBox WithText
      Height          =   345
      Left            =   1500
      TabIndex        =   3
      Top             =   630
      Width           =   5370
   End
   Begin VB.Frame Frame1
      Caption         =   "Search"
      Height          =   1650
      Left            =   180
      TabIndex        =   4
      Top             =   1110
      Width           =   2400
      Begin VB.OptionButton ScopeOf
         Caption         =   "Current &Procedure"
         Height          =   270
         Index           =   0
         Left            =   150
         TabIndex        =   5
         Top             =   270
         Width           =   2100
      End
      Begin VB.OptionButton ScopeOf
         Caption         =   "Current &Module"
         Height          =   270
         Index           =   1
         Left            =   150
         TabIndex        =   6
         Top             =   600
         Value           =   -1  'True
         Width           =   2100
      End
      Begin VB.OptionButton ScopeOf
         Caption         =   "&Current Project"
         Height          =   270
         Index           =   2
         Left            =   150
         TabIndex        =   7
         Top             =   930
         Width           =   2100
      End
      Begin VB.OptionButton ScopeOf
         Caption         =   "&Selected Text"
         Height          =   270
         Index           =   3
         Left            =   150
         TabIndex        =   8
         Top             =   1260
         Width           =   2100
      End
   End
   Begin VB.Label Label3
      Caption         =   "&Direction:"
      Height          =   240
      Left            =   2760
      TabIndex        =   9
      Top             =   1200
      Width           =   960
   End
   Begin VB.ComboBox Direction
      Left            =   3750
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   1140
      Width           =   1590
   End
   Begin VB.CheckBox WholeWord
      Caption         =   "Find Whole Word &Only"
      Height          =   270
      Left            =   2760
      TabIndex        =   11
      Top             =   1620
      Width           =   2700
   End
   Begin VB.CheckBox SameCase
      Caption         =   "Match Ca&se"
      Height          =   270
      Left            =   2760
      TabIndex        =   12
      Top             =   1950
      Width           =   2700
   End
   Begin VB.CheckBox AsPattern
      Caption         =   "&Use Pattern Matching"
      Height          =   270
      Left            =   2760
      TabIndex        =   13
      Top             =   2280
      Width           =   2700
   End
   Begin VB.CommandButton FindIt
      Caption         =   "Find &Next"
      Default         =   -1  'True
      Height          =   390
      Left            =   1080
      TabIndex        =   14
      Top             =   2940
      Width           =   1380
   End
   Begin VB.CommandButton CloseIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   5490
      TabIndex        =   15
      Top             =   2940
      Width           =   1380
   End
   Begin VB.CommandButton ReplaceIt
      Caption         =   "&Replace"
      Height          =   390
      Left            =   2550
      TabIndex        =   16
      Top             =   2940
      Width           =   1380
   End
   Begin VB.CommandButton ReplaceAllIt
      Caption         =   "Replace &All"
      Height          =   390
      Left            =   4020
      TabIndex        =   17
      Top             =   2940
      Width           =   1380
   End
End
Attribute VB_Name = "FindBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mReplaces As Boolean

Public Sub Open1(ByVal ForReplace As Boolean)
    mReplaces = ForReplace
    WhatText.Text = FindWhat
    Label2.Visible = ForReplace: WithText.Visible = ForReplace: ReplaceAllIt.Visible = ForReplace
    Caption = IIf(ForReplace, "Replace", "Find")
    ReplaceIt.Caption = IIf(ForReplace, "&Replace", "&Replace...")
    If Direction.ListCount = 0 Then Direction.AddItem "Down": Direction.AddItem "Up": Direction.ListIndex = 0
    Show vbModeless, MainWindow
    WhatText.SetFocus
    WhatText.SelStart = 0
    WhatText.SelLength = Len(WhatText.Text)
End Sub

Private Function ScopeNow() As Long
    Dim k As Long
    For k = 0 To 3
        If ScopeOf(k).Value Then ScopeNow = k
    Next
End Function

Private Sub Take()
    FindWhat = WhatText.Text
    FindWord = (WholeWord.Value = vbChecked)
    FindCase = (SameCase.Value = vbChecked)
    FindPattern = (AsPattern.Value = vbChecked)
End Sub

Private Sub FindIt_Click()
    On Error GoTo Fault
    Take
    MainWindow.FindNow Direction.ListIndex = 1, ScopeNow()
    Exit Sub
Fault:
    Oops "FindIt_Click"
End Sub

Private Sub ReplaceIt_Click()
    On Error GoTo Fault
    If Not mReplaces Then Take: Open1 True: Exit Sub
    Take
    MainWindow.ReplaceNow WithText.Text, Direction.ListIndex = 1, ScopeNow()
    Exit Sub
Fault:
    Oops "ReplaceIt_Click"
End Sub

Private Sub ReplaceAllIt_Click()
    On Error GoTo Fault
    Take
    MainWindow.ReplaceEverywhere WithText.Text, ScopeNow()
    Exit Sub
Fault:
    Oops "ReplaceAllIt_Click"
End Sub

Private Sub CloseIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "CloseIt_Click"
End Sub

Private Sub Form_Load()
    On Error GoTo Fault
    Dress Me
    Exit Sub
Fault:
    Oops "Form_Load"
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then Cancel = True: Hide
End Sub
