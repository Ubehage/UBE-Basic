VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

Public Name As String
Private Secret As Long

Public Sub Run()
End Sub

Private Sub Hidden()
End Sub

Public Function Peek() As Long
  Peek = Me.Secret
End Function
