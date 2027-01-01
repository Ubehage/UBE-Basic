Attribute VB_Name = "Calls"
' What the Immediate window calls: it stops, fails, has no end or ends the program, and the program still stands at its Stop.
Option Explicit

Public Sub Main()
    Debug.Print "begins"
    Stop
    Debug.Print "after the Stop"
    Stop
    Debug.Print "the end"
End Sub

Public Function Plus(ByVal N As Long) As Long
    Plus = N + 1
End Function

Public Function Stands(ByVal N As Long) As Long
    Stands = N * 2
    Stop
    Stands = Stands + Plus(1)
End Function

Public Function Boom(ByVal N As Long) As Long
    If N > 1 Then Err.Raise 1000, , "too many"
    Boom = N
End Function

Public Function NoEnd(ByVal N As Long) As Long
    NoEnd = NoEnd(N + 1) + 1
End Function

Public Sub Quit()
    Debug.Print "quits"
    End
End Sub

Public Function Leaves(ByVal N As Long) As Long
    If N > 0 Then End
End Function
