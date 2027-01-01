Attribute VB_Name = "TallyData"
' ThreadingModel=1: each thread of the program has these for itself, and Main runs on each.
Option Explicit
Public gCount As Long, gMains As Long, gName As String

Sub Main()
    gMains = gMains + 1
    gName = "none"
End Sub
