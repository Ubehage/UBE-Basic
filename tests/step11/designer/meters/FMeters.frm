VERSION 5.00
Begin VB.Form FMeters 
   Caption         =   "Meters"
   ClientHeight    =   3600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5400
   LinkTopic       =   "FMeters"
   ScaleHeight     =   3600
   ScaleWidth      =   5400
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Document"
      Height          =   495
      Left            =   3720
      TabIndex        =   2
      Top             =   2880
      Width           =   1455
   End
   Begin Meters.Pair Pair1 
      Height          =   1215
      Left            =   240
      TabIndex        =   1
      Top             =   1080
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   2143
   End
   Begin Meters.Meter Meter1 
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   873
      Caption         =   "Fuel"
      Value           =   65
   End
End
Attribute VB_Name = "FMeters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    MeterDoc.Show
End Sub
