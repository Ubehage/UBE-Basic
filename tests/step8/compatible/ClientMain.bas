Attribute VB_Name = "ClientMain"
' Is compiled for v1 of the component, and works with v2 and v3 in its place; with v4 only the class Plain can still be made.
Option Explicit

Private Wrong As Long
Private Count As Long

Public Sub Main()
    Dim a As Item, b As Item, k As Crate, s As Spot, o As Object, l As Listener, p As Plain
    Console.Show
    Set p = New Plain
    Check "Plain", p.Half(5), 2.5
    On Error Resume Next
    Set a = New Item
    If Err.Number <> 0 Then Console.WriteLine "New Item: error " & Err.Number: Err.Clear: Set k = New Crate: Console.WriteLine "New Crate: error " & Err.Number: End
    On Error GoTo 0
    Console.WriteLine "Item " & a.Version()
    Set l = New Listener
    l.Hear a
    a.Name = "one": Check "Name", a.Name, "one"
    a.Size = 5: Check "Size", a.Size, 5
    a.Size = 0: Check "events", l.Heard, " 5 0"
    a.Size = 7
    Check "Twice", a.Twice(21), 42
    s = a.Place(kindLarge)
    Check "Place", s.X & "," & s.Y, "2,7"
    Set k = New Crate
    Set b = k.Fetch()
    Check "Fetch", b.Name & " " & b.Twice(4), "made here 8"
    k.Take a
    Check "the same", k.Fetch() Is a, True
    Check "Fetch 2", k.Fetch().Name, "one"
    Set o = a
    Check "late", o.Name & " " & o.Twice(3), "one 6"
    Set b = o
    Check "back", b.Size, 7
    Check "TypeOf", TypeOf o Is Item, True
    Check "TypeName", TypeName(o), "Item"
    Console.WriteLine Count & " checks, " & Wrong & " wrong"
End Sub

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Want As Variant)
    Count = Count + 1
    If Got = Want Then Exit Sub
    Wrong = Wrong + 1
    Console.WriteLine "WRONG " & What & ": " & Got & " instead of " & Want
End Sub
