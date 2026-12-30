VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Counted"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Counts its objects in Running.Alive.
Option Explicit

Public Name As String

Private Sub Class_Initialize()
    Alive = Alive + 1
    Name = "n" & Alive
End Sub

Private Sub Class_Terminate()
    Alive = Alive - 1
End Sub
