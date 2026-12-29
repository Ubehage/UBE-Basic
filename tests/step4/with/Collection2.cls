VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Collection2"
Option Explicit

Public Item As String

Private Sub Class_Terminate()
    Item = ""
End Sub
