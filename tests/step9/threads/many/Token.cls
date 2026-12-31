VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Token"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' An object that tells which thread runs it.
Option Explicit
Public Event Rang(ByVal Number As Long)
Public Number As Long

Public Sub Ring()
    RaiseEvent Rang(Number)
End Sub

Public Function Where() As Long
    Where = App.ThreadID
End Function
