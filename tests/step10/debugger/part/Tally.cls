VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Tally"
Attribute VB_Creatable = True
Attribute VB_Exposed = True
Option Explicit

Public Sub Add(ByVal N As Long)
    Static calls As Long
    calls = calls + 1
    gCount = gCount + N
End Sub

Public Property Get Count() As Long
    Count = gCount
End Property
