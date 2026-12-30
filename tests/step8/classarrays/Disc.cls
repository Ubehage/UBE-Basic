VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Disc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements Figure
Public Radius As Double

Private Property Get Figure_Area() As Double
    Figure_Area = 3 * Radius * Radius
End Property
