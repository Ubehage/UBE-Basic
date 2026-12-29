VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Box"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements Figure

Public Side As Double

Private Property Get Figure_Area() As Double
    Figure_Area = Side * Side
End Property

Private Sub Figure_Grow(ByVal Factor As Double)
    Side = Side * Factor
End Sub

Public Function AsFigure() As Figure
    Set AsFigure = Me
End Function
