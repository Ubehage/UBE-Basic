VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GSink"
Option Explicit
' Handlers that do not match their event, and a WithEvents variable of a class without events.

Private WithEvents A As GSrc
Private WithEvents B As GSrc
Private WithEvents C As GSrc
Private WithEvents D As GSrc
Private WithEvents F As GSrc
Private WithEvents G As GSrc
Private WithEvents H As GSrc
Private WithEvents N As GSink

Private Sub A_E(ByVal N As Long)
    Beep
End Sub

Private Sub B_E(N As Long, S As String)
End Sub

Private Sub C_E(ByVal N As Integer, S As String)
End Sub

Private Function D_E(ByVal N As Long, S As String) As Long
End Function

Private Sub F_E(ByVal N As Long, Optional S As String)
End Sub

Private Sub G_E(ByVal Count As Long, Text As String)
End Sub

Private Sub H_Plain(ByVal X As Long)
End Sub
