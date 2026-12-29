VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Pub"
Option Explicit
' A Public WithEvents variable, set from outside the class; and a handler that is Public and Static.

Public WithEvents P As Src
Private WithEvents Q As Src

Public Sub UseQ(ByVal S As Src)
    Set Q = S
End Sub

Private Sub P_Ping()
    Log "pub ping " & P.Name
End Sub

Public Static Sub q_ping()
    Dim calls As Long
    calls = calls + 1
    Log "pub q ping " & calls
End Sub

Private Sub Class_Terminate()
    Log "term pub"
End Sub
