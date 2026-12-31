VERSION 5.00
Begin VB.Form FHeldCall 
   Caption         =   "Held"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3000
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   100
      TabIndex        =   0
      Text            =   "empty"
      Top             =   100
      Width           =   2000
   End
End
Attribute VB_Name = "FHeldCall"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Changes As Long

Private Sub Text1_Change()
    Dim s As String
    s = Text1.Text
    Changes = Changes + 1
End Sub
