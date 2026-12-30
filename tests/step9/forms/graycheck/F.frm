VERSION 5.00
Begin VB.Form F
   Caption         =   "GrayCheck"
   ClientHeight    =   2400
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   5400
   ScaleHeight     =   2400
   ScaleWidth      =   5400
   StartUpPosition =   0  'Manual
   Begin VB.CheckBox Flat
      Appearance      =   0  'Flat
      Caption         =   "Flat, left"
      Height          =   375
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Value           =   2  'Grayed
      Width           =   2400
   End
   Begin VB.CheckBox FlatRight
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Caption         =   "Flat, right"
      Height          =   375
      Left            =   2700
      TabIndex        =   1
      Top             =   150
      Value           =   2  'Grayed
      Width           =   2400
   End
   Begin VB.CheckBox Deep
      Caption         =   "3D, left"
      Height          =   375
      Left            =   150
      TabIndex        =   2
      Top             =   750
      Value           =   2  'Grayed
      Width           =   2400
   End
   Begin VB.CheckBox DeepRight
      Alignment       =   1  'Right Justify
      Caption         =   "3D, right"
      Height          =   375
      Left            =   2700
      TabIndex        =   3
      Top             =   750
      Value           =   2  'Grayed
      Width           =   2400
   End
   Begin VB.CheckBox FlatOff
      Appearance      =   0  'Flat
      Caption         =   "Flat, disabled"
      Enabled         =   0   'False
      Height          =   375
      Left            =   150
      TabIndex        =   4
      Top             =   1350
      Value           =   2  'Grayed
      Width           =   2400
   End
End
Attribute VB_Name = "F"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Flat_Click()
    Say "  Click, Value " & Flat.Value
End Sub
