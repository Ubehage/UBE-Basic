Attribute VB_Name = "WithLeak"
Option Explicit
' Memory stays flat over many With blocks: on a Type value (its Strings), on an element (its lock), on
' New objects, and on a With left by GoTo and run again. -d LONGRUN=1 runs ten times as many.

Private Type Rec
    S As String
    T As String
End Type

Private Recs() As Rec

Function MakeRec(ByVal I As Long) As Rec
    MakeRec.S = "value " & I
    MakeRec.T = String$(100, "x")
End Function

Sub Main(): Console.Show
    Dim i As Long, n As Long, total As Long, k As Long
#If LONGRUN Then
    n = 1000000
#Else
    n = 100000
#End If
    ReDim Recs(1 To 10)
    For i = 1 To n
        With MakeRec(i)
            total = total + Len(.S)
        End With
        With Recs(i Mod 10 + 1)
            .S = "element " & i
        End With
        With New Collection2
            .Item = "obj " & i
        End With
        k = 0
Again:
        With MakeRec(i)
            k = k + 1
            If k < 2 Then GoTo Again       ' left and run again: what it held is let go first
        End With
    Next
    ReDim Recs(1 To 5)                     ' no lock left behind
    Console.WriteLine "rounds " & n & " total " & total & " ok " & UBound(Recs)
End Sub
