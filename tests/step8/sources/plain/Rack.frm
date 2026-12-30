VERSION 5.00
Begin VB.Form Rack 
   Caption         =   "Made twice"
   ClientHeight    =   1200
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   4000
   ScaleHeight     =   1200
   ScaleWidth      =   4000
   Begin VB.CommandButton Cmd 
      Caption         =   "none"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton Cmd 
      Caption         =   "one"
      Height          =   375
      Index           =   1
      Left            =   1320
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton Cmd 
      Caption         =   "two"
      Height          =   375
      Index           =   2
      Left            =   2520
      TabIndex        =   2
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox Free 
      Height          =   360
      Left            =   120
      TabIndex        =   3
      Text            =   "text"
      Top             =   720
      Width           =   2400
   End
End
Attribute VB_Name = "Rack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
