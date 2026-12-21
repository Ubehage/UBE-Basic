VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Kid"
' A class whose property W takes an Optional argument before its value.
Option Explicit
Public M As Long

Property Get W(Optional J As String = "a") As Long
  W = M
End Property

Property Let W(Optional J As String = "a", ByVal NewV As Long)
  M = NewV
End Property
