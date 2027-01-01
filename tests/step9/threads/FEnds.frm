VERSION 5.00
Begin VB.Form FEnds 
   Caption         =   "Ends"
   ClientHeight    =   1200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3600
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   3600
End
Attribute VB_Name = "FEnds"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Refuses As Boolean

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Say Caption & " is asked, mode " & UnloadMode & ", on its own thread: " & (Val(Tag) = App.ThreadID)
    If Refuses Then Cancel = 1: Refuses = False: Say Caption & " stays"
End Sub
