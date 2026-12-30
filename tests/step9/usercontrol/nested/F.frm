VERSION 5.00
Begin VB.Form F
   Caption         =   "m173"
   ClientHeight    =   5000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   ScaleHeight     =   5000
   ScaleWidth      =   6000
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrClose
      Interval        =   1000
      Left            =   5400
      Top             =   4500
   End
   Begin NestedCtl.FC FC1
      Height          =   1500
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   2200
   Begin NestedCtl.TC TC1
      Height          =   900
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1500
   End
   End
   Begin NestedCtl.FC FC2
      Height          =   2200
      Left            =   2400
      TabIndex        =   2
      Top             =   60
      Width           =   2600
   Begin NestedCtl.FC FC3
      Height          =   1700
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2200
   Begin NestedCtl.TC TC2
      Height          =   900
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   1500
   End
   End
   End
   Begin VB.Frame Frame1
      Height          =   1500
      Left            =   60
      TabIndex        =   5
      Top             =   1700
      Width           =   2200
   Begin NestedCtl.TC TC3
      Height          =   900
      Left            =   120
      TabIndex        =   6
      Top             =   240
      Width           =   1500
   End
   End
   Begin NestedCtl.CC CC1
      Height          =   900
      Left            =   2400
      TabIndex        =   7
      Top             =   2400
      Width           =   1500
   End
   Begin NestedCtl.FC FC4
      Height          =   1500
      Left            =   2400
      TabIndex        =   8
      Top             =   3400
      Width           =   2200
   Begin VB.Frame Frame2
      Height          =   1300
      Left            =   60
      TabIndex        =   9
      Top             =   60
      Width           =   2000
   Begin NestedCtl.TC TC5
      Height          =   900
      Left            =   120
      TabIndex        =   10
      Top             =   240
      Width           =   1500
   End
   End
   End
   Begin NestedCtl.TC TC6
      Height          =   300
      Left            =   60
      TabIndex        =   11
      Top             =   4400
      Width           =   900
   End
   Begin NestedCtl.FC FC5
      Height          =   300
      Index           =   0
      Left            =   1000
      TabIndex        =   12
      Top             =   4400
      Width           =   900
   End
   Begin NestedCtl.TC TC7
      Height          =   300
      Left            =   2000
      TabIndex        =   13
      Top             =   4400
      Width           =   900
   End
   Begin VB.TextBox Text1
      Height          =   300
      Left            =   3000
      TabIndex        =   14
      Text            =   "outer"
      Top             =   4400
      Width           =   900
   End
   Begin NestedCtl.FC FC6
      Height          =   400
      Left            =   4700
      TabIndex        =   15
      Top             =   2400
      Width           =   900
   Begin NestedCtl.TC TC8
      Height          =   200
      Left            =   60
      TabIndex        =   16
      Top             =   60
      Width           =   600
   End
   Begin NestedCtl.TC TC9
      Height          =   200
      Left            =   60
      TabIndex        =   17
      Top             =   60
      Width           =   600
   End
   Begin NestedCtl.TC TC10
      Height          =   200
      Left            =   60
      TabIndex        =   18
      Top             =   60
      Width           =   600
   End
   End
   Begin NestedCtl.TC TC4
      Height          =   900
      Left            =   60
      TabIndex        =   19
      Top             =   3400
      Width           =   1500
   End
End
Attribute VB_Name = "F"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mTurn As Long

Private Sub Form_Unload(Cancel As Integer)
    Tell "Form_Unload"
End Sub

Private Sub Form_Terminate()
    Tell "Form_Terminate"
End Sub

Private Sub tmrClose_Timer()
    Dim s As String
    On Error Resume Next
    tmrClose.Enabled = False
    Tell "moved"
    TC9.ZOrder 0: TC4.ZOrder 0
    Set TC6.Container = FC1: Note s, "TC6"
    Load FC5(1): Note s, "Load"
    FC5(1).Visible = True
    Set TC7.Container = FC5(1): Note s, "TC7"
    Set Text1.Container = FC5(1): Note s, "Text1"
    s = s & " " & TC7.Container.Name & TC7.Container.Index
    DoEvents
    Tell "  " & s: s = ""
    Tell "Unload FC5(1)"
    Unload FC5(1): Note s, "Unload"
    s = s & " count " & Me.Controls.Count & " FC5 " & FC5.Count: Note s, "Count"
    s = s & " box " & TC7.Container.Name: Note s, "TC7.Container"
    s = s & " visible " & TC7.Visible: Note s, "TC7.Visible"
    s = s & " ask " & TC7.Ask: Note s, "TC7.Ask"
    s = s & " box " & Text1.Container.Name: Note s, "Text1.Container"
    s = s & " text " & Text1.Text: Note s, "Text1.Text"
    s = s & " hwnd " & (Text1.hWnd <> 0): Note s, "Text1.hWnd"
    Tell "  " & s
    Unload Me
End Sub
