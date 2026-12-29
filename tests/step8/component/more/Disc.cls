VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Disc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements UbeParts.Figure

Public Radius As Double

Private Property Get Figure_Area() As Double
    Figure_Area = Radius * Radius * 3
End Property

Private Sub Figure_Grow(ByVal Factor As Double)
    Radius = Radius * Factor
End Sub
