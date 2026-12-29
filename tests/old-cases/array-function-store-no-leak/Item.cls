VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Item"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String

Private Sub Class_Initialize()
  Live = Live + 1
End Sub

Private Sub Class_Terminate()
  Live = Live - 1
End Sub
