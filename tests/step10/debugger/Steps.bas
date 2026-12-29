Attribute VB_Name = "Steps"
' A program for the debugger: its lines are named in the scripts.
Option Explicit

Private Const LIMIT = 3
Private Const TITLE As String = "a ""title"""
Public Enum Colour
    Red = 1
    Green
End Enum
Public Type Point
    X As Long
    Y As Double
    Name As String * 5
    Marks(1 To 3) As Integer
End Type

Public Total As Long
Private mNames() As String
Private mFixed(0 To 2) As Long
Public Spot As Point
Private PerThread Own As Long

Sub Main()
    Dim i As Long, s As String, d As Double, v As Variant, p As Point
    Dim c As New Collection, a As Account, none As Account
    Dim list(1 To 2, 0 To 1) As Integer
    i = 5
    s = "text"
    For i = 1 To LIMIT
        Total = Total + Twice(i)
    Next
    If i > 100 Then
        s = "large"
    ElseIf i = 4 Then
        s = "four"
    Else
        s = "other"
    End If
    If Total = 1 Then
        d = 1
    End If
    Select Case s
    Case "one"
        d = 1
    Case "two", "four"
        d = 4
    Case Else
        d = 9
    End Select
    Do While i > 2
        i = i - 1
    Loop
    v = 12.5
    v = Array(1, "two", Null)
    p.X = 7: p.Y = 0.5: p.Name = "abc"
    p.Marks(2) = 22
    list(2, 1) = 21
    ReDim mNames(0 To 1)
    mNames(1) = "second"
    Set a = New Account
    a.Owner = "Ann"
    a.Deposit 100
    With a
        .Deposit 20
    End With
    c.Add a
    c.Add "b", "key"
    d = Sum(p, i)
    If i = 2 Then i = 3 Else i = 4
    Finish s
End Sub

Function Twice(ByVal N As Long) As Long
    Static calls As Integer
    calls = calls + 1
    Twice = N * 2
End Function

Function Sum(P As Point, N As Long) As Double
    Dim k As Long
    For k = 1 To 3
        Sum = Sum + P.Marks(k)
    Next
    N = N + 0
End Function

Private Sub Finish(Text As String)
    Debug.Print "end of " & Text; Total
    Text = ""
End Sub

Public Function Deep(ByVal N As Long) As Long
    If N = 0 Then Deep = 1: Exit Function
    Deep = Deep(N - 1) + 1
End Function
