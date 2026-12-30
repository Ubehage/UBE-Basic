VERSION 5.00
Begin VB.Form Look
   Caption         =   "Controls"
   ClientHeight    =   5550
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8400
   ScaleHeight     =   5550
   ScaleWidth      =   8400
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton B1
      Caption         =   "&Button"
      Default         =   -1  'True
      Height          =   375
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   1650
   End
   Begin VB.CommandButton B2
      Caption         =   "Disabled"
      Enabled         =   0   'False
      Height          =   375
      Left            =   150
      TabIndex        =   1
      Top             =   600
      Width           =   1650
   End
   Begin VB.CommandButton B3
      Caption         =   "Graphical"
      Height          =   375
      Left            =   150
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1050
      Width           =   1650
   End
   Begin VB.CommandButton B4
      BackColor       =   &H0080FFFF&
      Caption         =   "Yellow"
      Height          =   375
      Left            =   150
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1500
      Width           =   1650
   End
   Begin VB.CommandButton B5
      Caption         =   "Graph. off"
      Enabled         =   0   'False
      Height          =   375
      Left            =   150
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1950
      Width           =   1650
   End
   Begin VB.CheckBox K1
      Caption         =   "&Check"
      Height          =   270
      Left            =   150
      TabIndex        =   5
      Top             =   2475
      Value           =   1  'Checked
      Width           =   1650
   End
   Begin VB.CheckBox K2
      Caption         =   "Blue text"
      ForeColor       =   &H00C00000&
      Height          =   270
      Left            =   150
      TabIndex        =   6
      Top             =   2775
      Value           =   2  'Grayed
      Width           =   1650
   End
   Begin VB.CheckBox K3
      Alignment       =   1  'Right Justify
      Caption         =   "Blue at the right, two lines of it"
      ForeColor       =   &H00C00000&
      Height          =   450
      Left            =   150
      TabIndex        =   7
      Top             =   3075
      Value           =   1  'Checked
      Width           =   1650
   End
   Begin VB.CheckBox K4
      BackColor       =   &H0080FFFF&
      Caption         =   "Yellow ground"
      Height          =   270
      Left            =   150
      TabIndex        =   8
      Top             =   3600
      Width           =   1650
   End
   Begin VB.CheckBox K5
      Caption         =   "Graphical on"
      Height          =   375
      Left            =   150
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   3930
      Value           =   1  'Checked
      Width           =   1650
   End
   Begin VB.OptionButton O1
      Caption         =   "&Option"
      Height          =   270
      Left            =   150
      TabIndex        =   10
      Top             =   4425
      Value           =   -1  'True
      Width           =   1650
   End
   Begin VB.OptionButton O2
      Caption         =   "Blue option"
      ForeColor       =   &H00C00000&
      Height          =   270
      Left            =   150
      TabIndex        =   11
      Top             =   4725
      Width           =   1650
   End
   Begin VB.OptionButton O3
      Caption         =   "Disabled"
      Enabled         =   0   'False
      Height          =   270
      Left            =   150
      TabIndex        =   12
      Top             =   5025
      Width           =   1650
   End
   Begin VB.Frame F1
      Caption         =   "Frame"
      Height          =   825
      Left            =   2025
      TabIndex        =   13
      Top             =   75
      Width           =   1950
   End
   Begin VB.Frame F2
      BackColor       =   &H0080FFFF&
      Caption         =   "&Blue on yellow"
      ForeColor       =   &H00C00000&
      Height          =   825
      Left            =   2025
      TabIndex        =   14
      Top             =   975
      Width           =   1950
   End
   Begin VB.Frame F3
      Caption         =   ""
      Height          =   600
      Left            =   2025
      TabIndex        =   15
      Top             =   1875
      Width           =   1950
   End
   Begin VB.PictureBox P1
      Height          =   600
      Left            =   2025
      TabIndex        =   16
      Top             =   2580
      Width           =   1950
   End
   Begin VB.PictureBox P2
      BackColor       =   &H0080FFFF&
      Height          =   600
      Left            =   2025
      TabIndex        =   17
      Top             =   3255
      Width           =   1950
   End
   Begin VB.Label L1
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label with an edge"
      Height          =   270
      Left            =   2025
      TabIndex        =   18
      Top             =   3930
      Width           =   1950
   End
   Begin VB.Data D1
      Caption         =   "Data"
      Height          =   375
      Left            =   2025
      TabIndex        =   19
      Top             =   4275
      Width           =   1950
   End
   Begin VB.HScrollBar H1
      Height          =   255
      LargeChange     =   20
      Left            =   2025
      Max             =   100
      TabIndex        =   20
      Top             =   4755
      Value           =   30
      Width           =   1950
   End
   Begin VB.HScrollBar H2
      Enabled         =   0   'False
      Height          =   255
      Left            =   2025
      TabIndex        =   21
      Top             =   5070
      Width           =   1950
   End
   Begin VB.TextBox T1
      Height          =   315
      Left            =   4200
      TabIndex        =   22
      Text            =   "Text"
      Top             =   150
      Width           =   1950
   End
   Begin VB.TextBox T2
      Enabled         =   0   'False
      Height          =   315
      Left            =   4200
      TabIndex        =   23
      Text            =   "Disabled"
      Top             =   540
      Width           =   1950
   End
   Begin VB.TextBox T3
      Height          =   750
      Left            =   4200
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   24
      Text            =   "Several lines"
      Top             =   930
      Width           =   1950
   End
   Begin VB.ListBox S1
      Height          =   900
      Left            =   4200
      TabIndex        =   25
      Top             =   1770
      Width           =   1950
   End
   Begin VB.ListBox S2
      Height          =   900
      Left            =   4200
      Style           =   1  'Checkbox
      TabIndex        =   26
      Top             =   2760
      Width           =   1950
   End
   Begin VB.ComboBox M1
      Height          =   315
      Left            =   4200
      TabIndex        =   27
      Text            =   "Combo"
      Top             =   3750
      Width           =   1950
   End
   Begin VB.ComboBox M2
      Height          =   315
      Left            =   4200
      Style           =   2  'Dropdown List
      TabIndex        =   28
      Top             =   4140
      Width           =   1950
   End
   Begin VB.DriveListBox V1
      Height          =   315
      Left            =   4200
      TabIndex        =   29
      Top             =   4530
      Width           =   1950
   End
   Begin VB.VScrollBar V2
      Height          =   1500
      LargeChange     =   20
      Left            =   6375
      Max             =   100
      TabIndex        =   30
      Top             =   150
      Value           =   50
      Width           =   255
   End
   Begin VB.DirListBox R1
      Height          =   900
      Left            =   6375
      TabIndex        =   31
      Top             =   1770
      Width           =   1800
   End
   Begin VB.FileListBox R2
      Height          =   900
      Left            =   6375
      TabIndex        =   32
      Top             =   2760
      Width           =   1800
   End
   Begin VB.ListBox S3
      Enabled         =   0   'False
      Height          =   1095
      Left            =   6375
      Style           =   1  'Checkbox
      TabIndex        =   33
      Top             =   3750
      Width           =   1800
   End
End
Attribute VB_Name = "Look"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim c As Variant, i As Long
    For Each c In Array(S1, S2, S3, M1, M2)
        For i = 1 To 6: c.AddItem "Item " & i: Next
    Next
    S1.ListIndex = 1: M2.ListIndex = 0
    S2.Selected(1) = True: S3.Selected(1) = True
End Sub
