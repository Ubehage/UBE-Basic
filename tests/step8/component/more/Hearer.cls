VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hearer"
Option Explicit

Public WithEvents Source As UbeMore.Meter
Attribute Source.VB_VarHelpID = -1
Public Heard As String

Private Sub Source_Moved(ByVal Which As UbeParts.Gauge, ByVal Way As Long)
    Heard = Heard & "[" & Which.Label & " " & Which.Value & " " & Way & "]"
End Sub
