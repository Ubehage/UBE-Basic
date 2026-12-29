VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tools"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Function Twice(ByVal X As Double) As Double
    Twice = X * 2
End Function

Public Property Get Started() As Long
    Started = gStarted
End Property

Public Property Get Gauges() As Long
    Gauges = gGauges
End Property
