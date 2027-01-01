Attribute VB_Name = "Turns"
' The event of a control changes the control again, without end: there is no stack left for the next event.
Option Explicit

Public Sub Main()
    FTurns.Begin Val(Command$)
    Debug.Print "not reached"
End Sub
