VERSION 5.00
Begin VB.Form frmAuto 
   Caption         =   "Auto"
   ClientHeight    =   900
   ClientLeft      =   6600
   ClientTop       =   4900
   ClientWidth     =   2800
   ScaleHeight     =   900
   ScaleWidth      =   2800
   Begin VB.TextBox A 
      Height          =   300
      Left            =   120
      LinkItem        =   "Text1"
      LinkMode        =   1  'Automatic
      LinkTopic       =   "Src title|TheTopic"
      TabIndex        =   0
      Text            =   "own"
      Top             =   120
      Width           =   2000
   End
End
Attribute VB_Name = "frmAuto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Load()
    Say "D   frmAuto load, mode " & A.LinkMode & " [" & A.Text & "]"
End Sub
Private Sub A_Change()
    Say "D   A_Change [" & A.Text & "]"
End Sub
Private Sub A_LinkOpen(Cancel As Integer)
    Say "D   A_LinkOpen"
End Sub
Private Sub A_LinkClose()
    Say "D   A_LinkClose"
End Sub
Private Sub A_LinkError(LinkErr As Integer)
    Say "D   A_LinkError " & LinkErr
End Sub
