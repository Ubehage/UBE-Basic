VERSION 5.00
Begin VB.Form FDialog 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Dialog"
   ClientHeight    =   1500
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3000
   LinkTopic       =   "FDialog"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   3000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton OK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "FDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Mode As Long, Answer As String, NoClose As Boolean

Private Sub Form_Activate()
    Ev "FDialog.Activate"
    If Mode = 1 Then
        R "  inside: FMain enabled", FMain.Enabled
        On Error Resume Next
        FLast.Show
        R "  a modeless form from a modal one", Empty
        Unload FLast
        Answer = "yes"
        Me.Hide
        R "  after Hide", Me.Visible
    ElseIf Mode = 2 Then
        CloseLater Me
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Ev "FDialog.QueryUnload " & UnloadMode
    If NoClose Then Cancel = 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Ev "FDialog.Unload"
End Sub
