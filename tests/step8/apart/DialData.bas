Attribute VB_Name = "DialData"
' Each thread of the program with the windows has these for itself.
Option Explicit
Public gDials As Long, gMains As Long, gTurns As Long, gName As String

Sub Main()
    gMains = gMains + 1
    gName = "dial"
End Sub
