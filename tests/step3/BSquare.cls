VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BSquare"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Implements BShape after a Public variable, so BShape's slots are not the class's own first slots.
Implements BShape
Public Side As Long
Private Function BShape_Area() As Long
    BShape_Area = Side * Side
End Function
