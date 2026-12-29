VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DefRecord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mFields As DefFields
Public Other As New DefFields

Private Sub Class_Initialize()
    Set mFields = New DefFields
End Sub

Public Property Get Fields() As DefFields
Attribute Fields.VB_UserMemId = 0
    Set Fields = mFields
End Property
