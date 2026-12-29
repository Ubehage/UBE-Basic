Attribute VB_Name = "ObjLeaks"
Option Explicit
' Many objects made and dropped, with Strings in their variables, through interfaces, functions,
' properties, errors and As New: the memory in use must stay flat.

Sub Main(): Console.Show
    Dim i As Long, c As Leaf, d As Leaf, sq As Square, sh As Shape, n As New Leaf, fails As Long
    For i = 1 To 1000000
        Set c = New Leaf
        c.Title = "leaf " & i
        Set d = c.Twice()
        Set c.NextOne = d
        Set d = Nothing
        Set sq = New Square
        sq.Side = i Mod 100
        Set sh = sq
        If sh.Area() < 0 Then Console.WriteLine "bad area"
        n.Title = "n" & i
        If (i Mod 3) = 0 Then Set n = Nothing
        If Not TryBadCast(c) Then fails = fails + 1
    Next
    Console.WriteLine "fails=" & fails & " last=" & c.Title & " next=" & c.NextOne.Title
End Sub

Function TryBadCast(ByVal Obj As Leaf) As Boolean
    Dim s As Shape
    On Error GoTo Failed
    Set s = Obj
    TryBadCast = True
    Exit Function
Failed:
End Function
