Attribute VB_Name = "Objects"
' Classes that are changed while the program has objects of them: an old object, and a new one in each round.
Option Explicit

Public Alive As Long                ' how many coins there are
Public Type Pair
    Name As String
    Size As Long
End Type

Sub Main()
    Dim old As Vessel, k As Long, keep As Object
    Set old = New Vessel
    Set keep = old
    For k = 1 To 20
        Round old, k
        Late keep
        Stop
    Next
    Set keep = Nothing
    Set old = Nothing
    Debug.Print "coins " & Alive
End Sub

Sub Round(ByVal V As Vessel, ByVal K As Long)
    Dim fresh As Vessel
    Set fresh = New Vessel
    Debug.Print K & ": " & V.Work(K) & " / " & fresh.Work(K)
    V.Bell.Ring K
End Sub

Sub Late(ByVal What As Object)
    Debug.Print "late " & What.Count
End Sub
