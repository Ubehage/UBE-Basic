VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Bell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event Rang(ByVal Times As Long)
Public Event Broke(ByVal Why As String)

Public Sub Ring(ByVal Times As Long)
    RaiseEvent Rang(Times)
    If Times > 2 Then RaiseEvent Broke("too often")
End Sub
