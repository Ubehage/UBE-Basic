Attribute VB_Name = "ClientMain"
Option Explicit
' Arrays of a component's classes, by its type library and late bound.
Private mBad As Long, mCount As Long

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    mCount = mCount + 1
    If CStr(Got) <> CStr(Wanted) Then mBad = mBad + 1: Console.WriteLine "WRONG " & What & ": got <" & Got & ">, wanted <" & Wanted & ">"
End Sub

Sub Main()
    Dim r As Rows, part As Variant
    Console.Show
    Set r = New Rows
    For Each part In Array(1, 2, 3, 4, 5, 6)
        On Error Resume Next
        Err.Clear
        Select Case part
        Case 1: Early r
        Case 2: Records r
        Case 3: Mine r
        Case 4: Heard r
        Case 5: Late r
        Case 6: Wrong r
        End Select
        If Err.Number <> 0 Then mBad = mBad + 1: Console.WriteLine "WRONG part " & part & ": error " & Err.Number & " " & Err.Description
        On Error GoTo 0
        Console.WriteLine "part " & part & " done"
    Next
    r.Forget
    Check "cells left", r.Living, 0
    Console.WriteLine mCount & " checks, " & mBad & " wrong"
End Sub

Private Sub Early(ByVal R As Rows)
    Dim c() As Cell, g() As Cell, none() As Cell, f(1 To 2) As Cell, x As Cell
    c = R.Make(3)
    Check "Make", LBound(c) & UBound(c) & " " & c(1).Value & c(2).Value & c(3).Value, "13 102030"
    Check "Total", R.Total(c), 60
    Set x = c(1)
    R.Turn c
    Check "Turn", UBound(c) & " " & c(1).Value & c(3).Value & c(4).Value, "4 301099"
    Check "the same object", c(3) Is x, True
    R.Grid g
    Check "Grid", LBound(g, 1) & UBound(g, 1) & LBound(g, 2) & UBound(g, 2) & " " & g(2, 1).Value & (g(1, 0) Is g(2, 1)) & (g(1, 1) Is Nothing), "1201 21TrueTrue"
    R.Kept = c
    c(1).Value = 31
    Check "Kept", R.Kept()(1).Value & UBound(R.Kept), "314"
    Set f(1) = New Cell: f(1).Value = 5
    Set f(2) = f(1)
    Check "a fixed array", R.Total(f), 10
    none = R.Make(0)
    Dim n As Long
    On Error Resume Next
    n = UBound(none)
    Check "none", Err.Number, 9
    Err.Clear
End Sub

Private Sub Records(ByVal R As Rows)
    Dim p As Pair, q As Pair, x As Cell
    Set x = New Cell
    x.Value = 7
    Set p.One = x
    p.Many = R.Make(2)
    q = R.Paired(p)
    Check "Pair", p.One.Value & " " & x.Value & " " & q.One.Value & " " & UBound(q.Many) & (q.Many(2) Is p.Many(2)), "8 7 20 2True"
End Sub

Private Sub Mine(ByVal R As Rows)
    Dim s(0 To 2) As Figure, d As Disc, back() As Figure
    Set d = New Disc: d.Radius = 1: Set s(0) = d
    Set d = New Disc: d.Radius = 2: Set s(1) = d
    Set s(2) = New Figure
    Check "Areas", R.Areas(s), 15
    back = R.Same(s)
    Check "Same", (back(1) Is d) & TypeName(back(1)) & TypeName(back(2)), "TrueDiscFigure"
End Sub

Private Sub Heard(ByVal R As Rows)
    Dim h As New Hearer
    h.Listen R
    R.Announce 3
    Check "event", h.Heard & R.Announced, "3 3 30;6"
End Sub

Private Sub Late(ByVal R As Object)
    Dim v As Variant, c() As Cell, o() As Object
    v = R.Make(2)
    Check "late Make", TypeName(v) & UBound(v) & v(2).Value, "Object()220"
    c = v
    Check "late Total", R.Total(c), 30
    R.Turn c
    Check "late Turn", UBound(c) & c(1).Value & c(3).Value, "32099"
    Check "Told", R.Told(c), "Object() 1 3 Cell 20"
    R.Kept = c
    Check "late Kept", UBound(R.Kept), 3
End Sub

Private Sub Wrong(ByVal R As Object)
    Dim o(0 To 1) As Object, n As Long
    Set o(0) = New Collection
    On Error Resume Next
    n = R.Total(o)
    Check "an array of others", Err.Number, 13
    Err.Clear
End Sub
