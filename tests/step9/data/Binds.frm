VERSION 5.00
Begin VB.Form Binds 
   Caption         =   "Binds"
   ClientHeight    =   4200
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   6000
   ScaleHeight     =   4200
   ScaleWidth      =   6000
   Begin Binding.Giver Giver1 
      Height          =   480
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1200
   End
   Begin VB.TextBox Text1 
      DataField       =   "Name"
      BeginProperty DataFormat 
         Type            =   0
         Format          =   ""
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      DataSource      =   "Giver1"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   2400
   End
   Begin VB.TextBox Text2 
      DataField       =   "Points"
      DataSource      =   "Giver1"
      Height          =   300
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   2400
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Active"
      DataField       =   "Active"
      DataSource      =   "Giver1"
      Height          =   300
      Left            =   120
      TabIndex        =   3
      Top             =   1440
      Width           =   2400
   End
   Begin VB.Label Label1 
      DataField       =   "Name"
      DataSource      =   "Giver1"
      Height          =   300
      Left            =   120
      TabIndex        =   4
      Top             =   1800
      Width           =   2400
   End
   Begin VB.ComboBox Combo1 
      DataField       =   "Name"
      DataSource      =   "Giver1"
      Height          =   315
      Left            =   120
      TabIndex        =   5
      Top             =   2160
      Width           =   2400
   End
   Begin VB.ListBox List1 
      DataField       =   "Name"
      DataSource      =   "Giver1"
      Height          =   840
      Left            =   120
      TabIndex        =   6
      Top             =   2580
      Width           =   2400
   End
   Begin Binding.Meter Meter1 
      DataField       =   "Points"
      DataSource      =   "Giver1"
      Height          =   360
      Left            =   2760
      TabIndex        =   7
      Top             =   720
      Width           =   3000
   End
   Begin VB.TextBox Free 
      Height          =   300
      Left            =   2760
      TabIndex        =   8
      Top             =   1200
      Width           =   3000
   End
   Begin VB.PictureBox Picture1 
      Height          =   900
      Left            =   2760
      ScaleHeight     =   840
      ScaleWidth      =   1140
      TabIndex        =   9
      Top             =   1680
      Width           =   1200
   End
End
Attribute VB_Name = "Binds"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Text1_Change()
    Tell "Text1 " & Text1.Text
End Sub

Private Sub Check1_Click()
    Tell "Check1 " & Check1.Value
End Sub
