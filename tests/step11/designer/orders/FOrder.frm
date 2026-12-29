VERSION 5.00
Begin VB.Form FOrder 
   Caption         =   "Orders"
   ClientHeight    =   4695
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   6735
   LinkTopic       =   "Form1"
   ScaleHeight     =   4695
   ScaleWidth      =   6735
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer Clock 
      Interval        =   1000
      Left            =   6120
      Top             =   3600
   End
   Begin VB.CommandButton TakeIt 
      Caption         =   "&Take the order"
      Default         =   -1  'True
      Height          =   375
      Left            =   3600
      TabIndex        =   9
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton LeaveIt 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5160
      TabIndex        =   10
      Top             =   4200
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      Caption         =   "Sent by"
      Height          =   1455
      Left            =   3600
      TabIndex        =   5
      Top             =   1080
      Width           =   3015
      Begin VB.OptionButton Way 
         Caption         =   "Mail"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.OptionButton Way 
         Caption         =   "Messenger"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   720
         Width           =   1815
      End
      Begin VB.CheckBox Quick 
         Caption         =   "In a hurry"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   1080
         Width           =   1815
      End
   End
   Begin VB.ListBox Goods 
      Height          =   2790
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   3255
   End
   Begin VB.ComboBox Town 
      Height          =   315
      Left            =   3600
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   480
      Width           =   3015
   End
   Begin VB.TextBox Customer 
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Text            =   "Somebody"
      Top             =   480
      Width           =   3255
   End
   Begin VB.Label Label2 
      Caption         =   "T&own"
      Height          =   255
      Left            =   3600
      TabIndex        =   2
      Top             =   180
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "&Customer"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   180
      Width           =   1215
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00C00000&
      Height          =   1095
      Left            =   3600
      Shape           =   4  'Rounded Rectangle
      Top             =   2760
      Width           =   2295
   End
   Begin VB.Menu MenuFile 
      Caption         =   "&File"
      Begin VB.Menu MenuNew 
         Caption         =   "&New"
         Shortcut        =   ^N
      End
      Begin VB.Menu MenuEnd 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu MenuHelp 
      Caption         =   "&Help"
   End
End
Attribute VB_Name = "FOrder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Goods.AddItem "Apples"
    Goods.AddItem "Bread"
    Town.AddItem "Here"
    Town.AddItem "There"
    Town.ListIndex = 0
End Sub

Private Sub LeaveIt_Click()
    Unload Me
End Sub

Private Sub MenuEnd_Click()
    Unload Me
End Sub
