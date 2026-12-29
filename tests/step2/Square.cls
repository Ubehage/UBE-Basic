VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Square"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements Shape

Public Side As Long

Private Function Shape_Area() As Long
    Shape_Area = Side * Side
End Function

Private Property Get Shape_Label() As String
    Shape_Label = "square " & Side
End Property
