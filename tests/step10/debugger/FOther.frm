VERSION 5.00
Begin VB.Form FOther 
   Caption         =   "Other"
   ClientHeight    =   1200
   ClientLeft      =   60
   ClientTop       =   600
   ClientWidth     =   3600
   ScaleHeight     =   1200
   ScaleWidth      =   3600
End
Attribute VB_Name = "FOther"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Debug.Print "FOther is loaded"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "FOther is unloaded"
End Sub
