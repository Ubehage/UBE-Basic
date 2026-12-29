VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DefFields"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mItems(0 To 3) As DefField
Public Calls As Long

Private Sub Class_Initialize()
    Dim i As Long
    For i = 0 To 3
        Set mItems(i) = New DefField
        mItems(i).Name = "f" & i
        mItems(i).Value = i * 10
    Next
End Sub

Public Property Get Item(ByVal Index As Variant) As DefField
Attribute Item.VB_UserMemId = 0
    Dim i As Long
    Calls = Calls + 1
    For i = 0 To 3
        If VarType(Index) = vbString Then
            If StrComp(mItems(i).Name, Index, vbBinaryCompare) = 0 Then Set Item = mItems(i): Exit Property
        ElseIf i = Index Then
            Set Item = mItems(i): Exit Property
        End If
    Next
    Err.Raise 3265, "DefFields", "no field " & Index
End Property

Public Property Get Self() As DefFields
    Set Self = Me
End Property
