Attribute VB_Name = "Main"
' Step 2 of the compiler (compiler/DESIGN.md): classes and objects.
Option Explicit

Public Shared As Counter
Public Kept1 As Counter
Public Kept2 As Counter
Private Done As Long

Sub Main(): Console.Show
    TestBasics
    TestProperties
    TestInterfaces
    TestAsNew
    TestErrors
    TestErrKept
    Set Kept1 = New Counter
    Kept1.Title = "kept1"
    Set Kept2 = New Counter
    Kept2.Title = "kept2"
    TestShared
End Sub

Sub TestBasics()
    Dim a As Counter, b As Counter
    Console.WriteLine "a is nothing: " & (a Is Nothing)
    Set a = New Counter
    a.Title = "a"
    a.Add 5
    a.Add 2
    Console.WriteLine "a.Count = " & a.Count
    Set b = a
    Console.WriteLine "b is a: " & (b Is a)
    b.Add 1
    Console.WriteLine "a.Count after b.Add = " & a.Count
    Set b = a.Twice()
    Console.WriteLine b.Title & " " & b.Count
    Console.WriteLine "self is a: " & (a.Self() Is a)
    Set a = Nothing
    Console.WriteLine "after a = Nothing"
End Sub

Sub TestProperties()
    Dim c As Counter, d As Counter
    Set c = New Counter
    c.Title = "c"
    c.Count = 10
    Console.WriteLine "c.Count = " & c.Count
    Set d = New Counter
    d.Title = "d"
    Set c.NextOne = d
    Set d = Nothing
    Console.WriteLine "next: " & c.NextOne.Title
    c.NextOne.Add 3
    Console.WriteLine "next count: " & c.NextOne.Count
    c.Reset
    Console.WriteLine "after reset: " & c.Count
End Sub

Sub TestInterfaces()
    Dim sq As Square, sh As Shape, c As Counter, back As Square
    Set sq = New Square
    sq.Side = 4
    Set sh = sq
    Console.WriteLine "area: " & sh.Area() & " label: " & sh.Label
    Console.WriteLine "sh is sq: " & (sh Is sq)
    Console.WriteLine "TypeOf sh Is Square: " & (TypeOf sh Is Square)
    Console.WriteLine "TypeOf sq Is Shape: " & (TypeOf sq Is Shape)
    Set c = New Counter
    c.Title = "plain"
    Console.WriteLine "TypeOf c Is Shape: " & (TypeOf c Is Shape)
    Set back = sh
    Console.WriteLine "back side: " & back.Side
End Sub

Sub TestAsNew()
    Dim n As New Counter
    n.Title = "n1"
    n.Add 4
    Console.WriteLine "as new: " & n.Count
    Set n = Nothing
    Console.WriteLine "n is nothing: " & (n Is Nothing)
End Sub

Sub TestErrors()
    Dim c As Counter, sh As Shape
    On Error Resume Next
    c.Add 1
    Console.WriteLine "nothing call: " & Err.Number & " " & Err.Description
    Err.Clear
    Set sh = New Counter
    Console.WriteLine "bad cast: " & Err.Number & " " & Err.Description
    Err.Clear
    Set c = New Counter
    c.Title = "e"
    c.Count = -1
    Console.WriteLine "let error: " & Err.Number & " count " & c.Count
End Sub

Sub TestErrKept()
    Dim z As Noisy
    On Error Resume Next
    Err.Raise 1000, , "Mine"
    Set z = New Noisy
    Set z = Nothing
    Console.WriteLine "err after terminate: " & Err.Number & " " & Err.Description
End Sub

' Eight threads take and drop counts on one object at once; the last one drops the module's own count,
' and only then may the object end.
Sub TestShared()
    Dim i As Long
    Set Shared = New Counter
    Shared.Title = "shared"
    For i = 1 To 8
        CallNew Worker(i)
    Next
End Sub

Sub Worker(ByVal Id As Long)
    Dim i As Long, o As Counter
    For i = 1 To 200000
        Set o = Shared
        Set o = Nothing
    Next
    If AtomicAdd(Done, 1) = 8 Then
        Set Shared = Nothing
        Console.WriteLine "last worker released shared"
    End If
End Sub
