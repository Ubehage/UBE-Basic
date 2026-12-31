VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Clock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event Tick(ByVal Count As Long)
Public Rounds As Long

Public Sub Go()
    Rounds = Rounds + 1
    RaiseEvent Tick(Rounds)
End Sub
