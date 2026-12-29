VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeKnobs.ocx"
Begin VB.Form MoreForm 
   Caption         =   "More"
   ClientHeight    =   4000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7200
   LinkTopic       =   "Form2"
   ScaleHeight     =   4000
   ScaleWidth      =   7200
   StartUpPosition =   3  'Windows Default
   Begin UbeKnobs.Knob Pictured 
      Height          =   1500
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   2646
      Value           =   5
      Caption         =   "picture"
      Picture         =   "MoreForm.frx":0000
   End
   Begin UbeKnobs.Knob Streamed 
      Height          =   1500
      Left            =   3360
      TabIndex        =   1
      Top             =   120
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   2646
      OleObjectBlob   =   "MoreForm.frx":09A2
   End
   Begin Hosting.Wrap Wrap1 
      Height          =   1800
      Left            =   120
      TabIndex        =   2
      Top             =   1800
      Width           =   3600
      _ExtentX        =   6350
      _ExtentY        =   3175
   End
End
Attribute VB_Name = "MoreForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Heard As Long

Private Sub Wrap1_Told(ByVal Value As Long)
    Heard = Value
End Sub
