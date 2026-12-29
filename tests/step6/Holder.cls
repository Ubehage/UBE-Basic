VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Any As Variant
Private Inner As Variant

Private Sub Class_Initialize()
    Inner = "inner"
End Sub

Private Sub Class_Terminate()
    Gone = Gone + 1
End Sub

Public Property Get Number() As Long
Attribute Number.VB_UserMemId = 0
    Number = 12
End Property
