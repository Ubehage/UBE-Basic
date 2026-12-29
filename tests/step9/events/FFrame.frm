VERSION 5.00
Begin VB.MDIForm FFrame
   Caption         =   "Frame"
   ClientHeight    =   6000
   ClientLeft      =   1500
   ClientTop       =   1500
   ClientWidth     =   9000
   Begin VB.PictureBox Pic
      Align           =   1  'Align Top
      Height          =   750
      Left            =   0
      ScaleHeight     =   690
      ScaleWidth      =   8940
      TabIndex        =   0
      Top             =   0
      Width           =   9000
   End
End
Attribute VB_Name = "FFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub MDIForm_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Frame.Context " & X & "," & Y
End Sub
Private Sub Pic_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Pic.Context " & X & "," & Y
End Sub
Private Sub MDIForm_Help(Cancel As Boolean)
    Ev "Frame.Help"
End Sub
Private Sub MDIForm_MenuOpen()
    Ev "Frame.MenuOpen"
End Sub
Private Sub MDIForm_MenuClose()
    Ev "Frame.MenuClose"
End Sub
Private Sub MDIForm_Move()
    Ev "Frame.Move"
End Sub
Private Sub MDIForm_SizeMoveBegin()
    Ev "Frame.SizeMoveBegin"
End Sub
Private Sub MDIForm_SizeMoveEnd()
    Ev "Frame.SizeMoveEnd"
End Sub
