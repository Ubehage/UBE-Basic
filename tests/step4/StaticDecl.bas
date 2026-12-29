Attribute VB_Name = "StaticDecl"
Option Explicit
' Static errors found when the names are checked.

Sub Main()
    Static n As Long
    Dim n As Long
End Sub

Sub Twice()
    Static k As Long
    Static k As String
End Sub

Sub Param(ByVal p As Long)
    Static p As Long
End Sub

Static Sub AllOf()
    Dim a As Long
    Static a As Long
End Sub
