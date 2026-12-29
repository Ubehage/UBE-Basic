VERSION 5.00
Begin VB.Form LiveForm 
   Caption         =   "SysInfo live"
   ClientHeight    =   4000
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   7000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4000
   ScaleWidth      =   7000
   Begin VB.TextBox Box 
      Height          =   3800
      Left            =   100
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   100
      Width           =   6800
   End
End
Attribute VB_Name = "LiveForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Note "QueryUnload " & UnloadMode
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Note "Unload"
End Sub
