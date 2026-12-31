VERSION 5.00
Begin VB.Form FEnd 
   Caption         =   "ThreadEnd"
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3600
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3600
End
Attribute VB_Name = "FEnd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If gQuiet Then Exit Sub
    Say "asked " & UnloadMode
    If InStr(Command$, "stay") > 0 Then Cancel = 1
    If InStr(Command$, "asks") > 0 Then MsgBox "Save the changes?"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim t As Single
    If gQuiet Then Exit Sub
    t = Timer
    If InStr(Command$, "slow") > 0 Then
        Do While Timer >= t And Timer < t + 3: Loop
    End If
    Say "gone"
End Sub
