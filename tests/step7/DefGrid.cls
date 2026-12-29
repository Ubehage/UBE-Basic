VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DefGrid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mCells(0 To 3, 0 To 3) As Double

Public Property Get Cell(ByVal X As Long, Optional ByVal Y As Long = 1) As Double
Attribute Cell.VB_UserMemId = 0
    Cell = mCells(X, Y)
End Property

Public Property Let Cell(ByVal X As Long, Optional ByVal Y As Long = 1, ByVal V As Double)
    mCells(X, Y) = V
End Property

Public Sub Twice()
    Me(3, 3) = Me(3, 3) * 2
End Sub
