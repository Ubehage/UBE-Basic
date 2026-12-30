VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Rows"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' Records of the program's own: what a data source of UBE can give on every system.
Option Explicit
Private mCells As New Collection       ' "name|number"
Public Count As Long
Public Current As Long

Public Sub Add(ByVal Name As Variant, ByVal Points As Variant, ByVal Active As Boolean)
    Count = Count + 1
    Store "Name", Name: Store "Points", Points: Store "Active", Active
End Sub

Private Sub Store(ByVal Field As String, ByVal Value As Variant)
    Dim c As New Cell
    c.Value = Value
    mCells.Add c, Field & "|" & Count
End Sub

Public Property Get Fields(ByVal Name As String) As Cell
    Set Fields = mCells(Name & "|" & Current)
End Property

Public Property Get BOF() As Boolean
    BOF = Current < 1
End Property

Public Property Get EOF() As Boolean
    EOF = Current > Count
End Property
