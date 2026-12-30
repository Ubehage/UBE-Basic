VERSION 5.00
Begin VB.MDIForm FormM 
   BackColor       =   &H8000000C&
   Caption         =   "Active form M"
   ClientHeight    =   4000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Bar 
      Align           =   1  'Align Top
      Height          =   500
      Left            =   0
      ScaleHeight     =   440
      ScaleWidth      =   6940
      TabIndex        =   0
      Top             =   0
      Width           =   7000
      Begin VB.TextBox Find 
         Height          =   300
         Left            =   60
         TabIndex        =   1
         Text            =   "find"
         Top             =   60
         Width           =   2000
      End
   End
End
Attribute VB_Name = "FormM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub MDIForm_Activate()
    Heard "M Activate"
End Sub

Private Sub MDIForm_Deactivate()
    Heard "M Deactivate"
End Sub
