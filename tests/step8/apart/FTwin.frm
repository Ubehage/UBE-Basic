VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeDials.ocx"
Begin VB.Form FTwin 
   Caption         =   "Twin"
   ClientHeight    =   2400
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   3000
   StartUpPosition =   0  'Manual
   Begin UbeDials.Dial Dial1 
      Height          =   900
      Left            =   300
      TabIndex        =   0
      Top             =   120
      Width           =   2400
   End
   Begin UbeDials.Dial Dial2 
      Height          =   900
      Left            =   300
      TabIndex        =   1
      Top             =   1260
      Width           =   2400
   End
End
Attribute VB_Name = "FTwin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Heard As Long, Astray As Long

Private Sub Dial1_Turned(ByVal By As Long, ByVal Thread As Long)
    Heard = Heard + By
    If Thread <> App.ThreadID Then Astray = Astray + 1
End Sub
