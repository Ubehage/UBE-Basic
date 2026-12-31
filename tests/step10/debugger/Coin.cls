VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Coin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Counts its objects in Objects.Alive.
Option Explicit

Public Worth As Long

Private Sub Class_Initialize()
    Alive = Alive + 1
    Worth = 5
End Sub

Private Sub Class_Terminate()
    Alive = Alive - 1
End Sub
