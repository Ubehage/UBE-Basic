VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Shape"
Option Explicit

Private mCells(1 To 3, 1 To 3) As Long

Public Function Area(ByVal Width As Long, Optional ByVal Height As Long = 1) As Long
    Area = Width * Height
End Function

Public Property Get Cell(ByVal Row As Long, ByVal Col As Long) As Long
    Cell = mCells(Row, Col)
End Property

Public Property Let Cell(ByVal Row As Long, ByVal Col As Long, ByVal NewValue As Long)
    mCells(Row, Col) = NewValue
End Property
