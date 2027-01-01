Attribute VB_Name = "Main"
Option Explicit
Sub Main()
    Dim i As Long
    TkStart "Load", 600
    For i = 1 To Val(Command$): CallNew Spin(): Next i
End Sub
Sub Spin()
    Burn 600000
End Sub
