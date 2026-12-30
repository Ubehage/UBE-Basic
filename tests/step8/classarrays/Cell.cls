VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Cell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Value As Long

Private Sub Class_Initialize()
    Alive = Alive + 1
End Sub

Private Sub Class_Terminate()
    Alive = Alive - 1
End Sub
