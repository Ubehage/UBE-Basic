VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sleeper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Plain As Long

Private Sub Class_Initialize()
    Count = Count + 1000
End Sub

Public Property Get Coded() As Long
    Count = Count + 10
    Coded = Count
End Property

Public Property Get Whole() As Long
Attribute Whole.VB_UserMemId = 0
    Count = Count + 20
    Whole = Count
End Property

Public Sub Act()
    Count = Count + 30
End Sub
