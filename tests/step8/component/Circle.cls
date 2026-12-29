VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Circle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements Figure
Implements Namer
Public Radius As Double

Private Property Get Figure_Area() As Double
    Figure_Area = 3 * Radius * Radius
End Property

Private Property Get Namer_Title() As String
    Namer_Title = "circle " & Radius
End Property

Private Sub Figure_Grow(ByVal Factor As Double)
    Radius = Radius * Factor
End Sub
