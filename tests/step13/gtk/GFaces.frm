VERSION 5.00
Begin VB.GtkForm GFaces
   Caption         =   "Faces of GTK"
   ClientHeight    =   3900
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   7500
   Begin VB.GtkCommandButton Command1
      Caption         =   "Icon"
      Height          =   1000
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   240
      Width           =   1600
   End
   Begin VB.GtkCommandButton Command2
      Caption         =   "Disk"
      Height          =   1000
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   240
      Width           =   1600
   End
   Begin VB.GtkCommandButton Command3
      Caption         =   "Clear edge"
      Height          =   1000
      Left            =   3840
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   240
      Width           =   1600
   End
   Begin VB.GtkCommandButton Command4
      Caption         =   "Off"
      Enabled         =   0   'False
      Height          =   1000
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
      Width           =   1600
   End
   Begin VB.GtkCommandButton Command5
      Caption         =   "Off too"
      Enabled         =   0   'False
      Height          =   1000
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1440
      Width           =   1600
   End
   Begin VB.GtkCommandButton Command6
      Caption         =   ""
      Height          =   1000
      Left            =   3840
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1440
      Width           =   1600
   End
   Begin VB.GtkCheckBox Check1
      Caption         =   "Check"
      Height          =   1000
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2640
      Width           =   1600
   End
   Begin VB.GtkCheckBox Check2
      Caption         =   "On"
      Height          =   1000
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2640
      Value           =   1  'Checked
      Width           =   1600
   End
   Begin VB.GtkOptionButton Option1
      Caption         =   "One"
      Height          =   1000
      Left            =   3840
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2640
      Width           =   1600
   End
   Begin VB.GtkOptionButton Option2
      Caption         =   "Two"
      Height          =   1000
      Left            =   5640
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2640
      Value           =   -1  'True
      Width           =   1600
   End
   Begin VB.GtkCommandButton Plain
      Caption         =   "No Style, no picture"
      Height          =   1000
      Left            =   5640
      TabIndex        =   10
      Top             =   240
      Width           =   1600
   End
   Begin VB.GtkPictureBox Picture1
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   480
      Left            =   5640
      TabIndex        =   11
      Top             =   1440
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.GtkPictureBox Picture2
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   480
      Left            =   6240
      TabIndex        =   12
      Top             =   1440
      Visible         =   0   'False
      Width           =   480
   End
End
Attribute VB_Name = "GFaces"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub Command2_Click()
    Tell "Command2 Click"
End Sub

Private Sub Check1_Click()
    Tell "Check1 Click " & Check1.Value
End Sub
