VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "DebugBox.ocx"
Begin VB.Form FHost 
   Caption         =   "Host"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   600
   ClientWidth     =   3600
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   Begin DebugBox.Counter Box 
      Height          =   615
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   2415
   End
   Begin VB.TextBox Field 
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Text            =   "zero"
      Top             =   960
      Width           =   2415
   End
End
Attribute VB_Name = "FHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Box_Counted(ByVal Total As Long)
    Heard = Total
End Sub
