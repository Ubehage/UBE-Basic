Attribute VB_Name = "WithParse"
Option Explicit
' With errors the parser finds.

Private Type R
    A As Long
End Type

Sub Outside()
    Dim x As Long
    x = .A
End Sub

Sub Statement()
    .A = 1
End Sub

Sub NoValue()
    With
    End With
End Sub

Sub EndAlone()
    End With
End Sub

Sub NoEnd()
    Dim r As R
    With r
        .A = 1
End Sub
