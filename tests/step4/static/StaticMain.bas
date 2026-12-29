Attribute VB_Name = "StaticMain"
Option Explicit
' Step 4: Static locals and Static procedures (01-language.md "Static"). In a standard module one copy
' (shared by every call); in a class one copy per object. Every check prints "ok name" or "FAIL name".

Private Type Pt
    X As Long
    Tag As String
End Type

Private Fails As Long
Private n As Long                  ' a module variable with the name of a Static local

Sub Main(): Console.Show
    Dim i As Long, s As String
    For i = 1 To 3
        s = s & Counter()
    Next
    Chk "counter", s, "123"
    Chk "module variable apart", n, "0"
    s = ""
    For i = 1 To 3
        s = s & " " & AllStatic(i)
    Next
    Chk "static procedure", s, " 1:1 2:3 3:6"
    s = ""
    For i = 1 To 3
        s = s & Texts()
    Next
    Chk "string", s, "aaaaaa"
    Chk "arrays", Arrays() & Arrays() & Arrays(), "2/1 4/2 6/3 "
    Chk "udt", Point() & Point(), "1p 2pp "
    Chk "as new once", Shared() & Shared() & Shared(), "123"
    Chk "nested block", Nested(True) & Nested(False) & Nested(True), "1 1 2 "
    Chk "two procedures", Counter2() & Counter2() & Counter(), "124"
    Value = 5
    Value = 7
    Chk "property get and let apart", Value & " " & Value, "11 12"
    Chk "recursion", Deep(4), "4"
    TestClass
    TestStore
    Console.WriteLine "fails " & Fails
End Sub

Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Name
    Else
        Console.WriteLine "FAIL " & Name & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub

Function Counter() As Long
    Static n As Long
    n = n + 1
    Counter = n
End Function

Function Counter2() As Long
    Static n As Long
    n = n + 1
    Counter2 = n
End Function

Static Function AllStatic(ByVal Add As Long) As String
    Dim count As Long, total As Long
    count = count + 1
    total = total + Add
    AllStatic = count & ":" & total
End Function

Function Texts() As String
    Static t As String
    t = t & "a"
    Texts = t
End Function

Function Arrays() As String
    Static fixed(1 To 3) As Long, dyn() As Long, calls As Long
    calls = calls + 1
    fixed(2) = fixed(2) + 2
    ReDim Preserve dyn(1 To calls)
    Arrays = fixed(2) & "/" & UBound(dyn) & " "
End Function

Function Point() As String
    Static p As Pt
    p.X = p.X + 1
    p.Tag = p.Tag & "p"
    Point = p.X & p.Tag & " "
End Function

Function Shared() As Long
    Static m As New Made           ' made once
    m.Count = m.Count + 1
    Shared = m.Count
End Function

Function Nested(ByVal Go As Boolean) As String
    If Go Then
        Static k As Long
        k = k + 1
    End If
    Nested = k & " "
End Function

Property Get Value() As Long
    Static v As Long
    v = v + 1
    Value = v + 10
End Property

Property Let Value(ByVal NewValue As Long)
    Static v As Long
    v = v + NewValue
End Property

Function Deep(ByVal Level As Long) As Long
    Static depth As Long
    depth = depth + 1
    If Level > 1 Then Deep = Deep(Level - 1) Else Deep = depth
End Function

Sub TestClass()
    Dim a As New Tally, b As New Tally
    Chk "class per object", a.Bump() & a.Bump() & b.Bump() & a.Bump(), "1213"
    Chk "class static procedure", a.Both() & " " & a.Both() & " " & b.Both(), "1x 2xx 1x"
    Chk "class as new per object", a.Keep() & a.Keep() & b.Keep(), "121"
End Sub

Sub TestStore()
    Dim o As New Made
    Level = 4
    Chk "module property let", Level, "41"
    Store.Level = 5
    Chk "module.property let", Store.Level, "52"
    o.Count = 9
    Set Held = o
    Chk "module property set", Held.Count, "9"
    Set Store.Held = Nothing
    Chk "module.property set", Store.Held Is Nothing, "True"
    Cell(3) = 20
    Chk "module property let with argument", Cell(1), "18"
    Store.Cell(2) = 30
    Chk "module.property let with argument", Store.Cell(0), "28"
End Sub
