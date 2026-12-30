VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Hearer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mRows As Rows
Public Heard As String

Public Sub Listen(ByVal R As Rows)
    Set mRows = R
End Sub

Private Sub mRows_Passed(ByRef List() As Cell, ByVal Count As Long)
    Heard = Heard & UBound(List) & " " & Count & " " & List(Count).Value & ";"
    ReDim List(0 To 6)
End Sub
