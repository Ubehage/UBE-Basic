VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeGive.ocx"
Begin VB.Form TakeForm 
   Caption         =   "Data sources of a library"
   ClientHeight    =   2100
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   6000
   ScaleHeight     =   2100
   ScaleWidth      =   6000
   Begin UbeGive.Tap Tap1 
      Height          =   480
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1200
   End
   Begin VB.TextBox Text1 
      DataField       =   "Name"
      DataSource      =   "Tap1"
      Height          =   360
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   2400
   End
   Begin VB.TextBox Text2 
      DataField       =   "Points"
      DataSource      =   "Tap1"
      Height          =   360
      Left            =   2640
      TabIndex        =   2
      Top             =   720
      Width           =   2400
   End
   Begin VB.TextBox Free1 
      Height          =   360
      Left            =   120
      TabIndex        =   3
      Top             =   1320
      Width           =   2400
   End
   Begin VB.TextBox Free2 
      Height          =   360
      Left            =   2640
      TabIndex        =   4
      Top             =   1320
      Width           =   2400
   End
End
Attribute VB_Name = "TakeForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
