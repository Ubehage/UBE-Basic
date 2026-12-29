Attribute VB_Name = "ArrLeak"
Option Explicit
' Memory must stay flat: build with -d LONGRUN=1 for ten times the rounds and compare the peak memory
' (measured from outside).
Public ItemsGone As Long
Public Quiet As Boolean
Private Fixed(3) As String

Function Words(ByVal n As Long) As String()
    Dim r() As String, i As Long
    ReDim r(n - 1)
    For i = 0 To n - 1
        r(i) = "w" & i
    Next
    Words = r
End Function

Function Total(v() As String) As Long
    Total = UBound(v) - LBound(v) + 1
End Function

Sub Touch(s As String)
    s = s & "."
End Sub

Sub Main(): Console.Show
    Dim i As Long, rounds As Long, s() As String, o() As ArrItem, h As ArrHolder, c() As String, n As Long
    Dim m(1 To 2, 1 To 3) As String
#If LONGRUN Then
    rounds = 1000000
#Else
    rounds = 100000
#End If
    Quiet = True
    For i = 1 To rounds
        ReDim s(3)
        s(1) = "x" & i
        ReDim Preserve s(5)
        ReDim Preserve s(2)
        c = s
        s = Words(4)
        n = n + Total(s) + UBound(Words(2))
        Touch s(2)
        ReDim o(1)
        Set o(0) = New ArrItem
        Set o(0).Child = New ArrItem
        Fixed(i Mod 4) = "y" & i
        m(1, 3) = m(1, 3) & "z"
        If i Mod 5 = 0 Then Erase m
        Set h = New ArrHolder
        h.Fill "z"
        Erase c
    Next
    Erase o
    Set h = Nothing
    Console.WriteLine "rounds " & rounds & " n " & n & " items gone " & ItemsGone
End Sub
