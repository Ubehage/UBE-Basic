Attribute VB_Name = "LateUse"
' Late binding: what is not in LateCalls (which is compared with VB6): objects that live and die, errors half way, With,
' For Each, interfaces, objects in arrays in Variants, CallByName, threads.
Option Explicit

Private mLiving As Long
Private mChecks As Long
Private mFailed As Long
Private mCalls As Long

Public Sub CountLiving(ByVal N As Long)
    mLiving = mLiving + N
End Sub

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Want As Variant)
    mChecks = mChecks + 1
    If VarType(Got) = VarType(Want) Then If Got = Want Then Exit Sub
    mFailed = mFailed + 1
    Console.WriteLine "FAILED " & What & ": " & TypeName(Got) & " " & Got & ", wanted " & TypeName(Want) & " " & Want
End Sub

' No object is left from the part that ran.
Private Sub Gone(ByVal What As String)
    Check What & ": objects left", mLiving, 0&
    mLiving = 0
End Sub

Public Sub Main()
    Dim i As Long
    Console.Show
    If Command$ = "mem" Then
        ' the same again and again: memory must stay flat
        For i = 1 To 20000
            Call Fields: Call Arguments: Call ByRefs: Call HalfWay: Call Indexes: Call Withs: Call Loops: Call Shapes: Call Names: Call Typed
        Next
        Call Gone("Rounds")
    End If
    Call Fields: Gone "Fields"
    Call Arguments: Gone "Arguments"
    Call ByRefs: Gone "ByRefs"
    Call HalfWay: Gone "HalfWay"
    Call Indexes: Gone "Indexes"
    Call Withs: Gone "Withs"
    Call Loops: Gone "Loops"
    Check "FirstNamed", FirstNamed("b"), "b": Gone "FirstNamed"
    Call Shapes: Gone "Shapes"
    Call Names: Gone "Names"
    Call Typed: Gone "Typed"
    Call Threads: Gone "Threads"
    Console.WriteLine mChecks & " checks, " & mFailed & " failed"
End Sub

Private Sub Fields()
    Dim o As Object, v As Variant, c As Object
    Set o = New LateItem
    o.Name = "n" & 1: Check "Name", o.Name, "n1"
    o.name = 5: Check "Name = 5", o.NAME, "5"
    o.Weight = "1.25": Check "Weight", o.Weight, CDec("1.25")
    o.Weight = o.Weight + 1: Check "Weight + 1", o.Weight, CDec("2.25")
    o.Flag = 7: Check "Flag", o.Flag, True
    o.Day1 = #2/3/2020#: Check "Day1", o.Day1, #2/3/2020#
    o.Money = 1.5: Check "Money", o.Money, 1.5@
    o.Data = Array(1, 2, 3): Check "Data", UBound(o.Data), 2^
    v = o.Data: Check "Data(1)", v(1), 2
    Set o.Data = o.Make("d"): Check "Set Data", o.Data.Name, "d"
    o.Data = Empty
    Set o.Child = o.Make("child"): Set o.Child.Child = o.Make("grandchild")
    Check "Child.Child", o.Child.Child.Name, "grandchild"
    o.Child.Child.Name = "x": Check "Child.Child.Name =", o.Child.Child.Name, "x"
    Set o.Mate = o.Child: Check "Mate", o.Mate Is o.Child, True
    Set o.Mate = Nothing: Check "Mate Nothing", o.Mate Is Nothing, True
    o.Auto.Add 3: Check "Auto", o.Auto.Count, 1^
    Set c = o.Parts: c.Add "p": Check "Parts", o.Parts(1), "p"
    Check "TypeName", TypeName(o), "LateItem"
    Check "TypeOf", TypeOf o Is LateItem, True
    Check "TypeOf Collection", TypeOf o Is Collection, False
    On Error Resume Next
    o.Big = 5: Check "Big", CStr(o.Big) & TypeName(o.Big), "5Long128"
    Set o.Mate = c: Check "Mate = Collection", Err.Number, 13&: Err.Clear
    o.Money = "abc": Check "Money = abc", Err.Number, 13&: Err.Clear
    o.Hidden: Check "Hidden", Err.Number, 438&: Err.Clear
    o.Secret: Check "Secret", Err.Number, 438&: Err.Clear
    o.Area: Check "Area", Err.Number, 438&: Err.Clear
    o.LateShape_Area: Check "LateShape_Area", Err.Number, 438&: Err.Clear
End Sub

Private Sub Arguments()
    Dim o As Object, v As Variant, s As String, b As Byte
    Set o = New LateItem
    b = 2: s = "text": v = "12"
    Check "Pair", o.Pair(o, s, v), "LateItem,text,12"
    Check "Pair, Nothing", o.Pair(Nothing, s & s, b), "Nothing,texttext,2"
    Check "Pair, named", o.Pair(N:=3, B:="b", A:=o.Make("t")), "LateItem,b,3"
    Check "Pair, one named", o.Pair(o.Parts, N:=3, B:=4), "Collection,4,3"
    Check "Sum", o.Sum(1, "2", 3, b, v, 5), 25#
    Check "Total", o.Total(), 0&
    Check "Total 1", o.Total(b), 2&
    Check "Total 5", o.Total(1, 2&, 3#, "4", b), 12&
    Check "chain", o.Add(1).Add(2, "k").Add(Key:="z", Part:=3).Parts.Count, 3^
    Check "key", o.Parts("k"), 2
    Check "nested", o.Total(o.Total(1, o.Total(2, 3)), o.Total(4)), 10&
    Set v = o
    Check "Variant", v.Total(1, 2), 3&
    Check "Variant, temporary", v.Make("q").Name, "q"
    v.Name = "vn": Check "Variant, Let", o.Name, "vn"
    Check "in an expression", "<" & v.Name & v.Total(1) + 1 & ">", "<vn2>"
    If o.Flag Then Check "Flag", 1, 2
    If Not v.Flag Then v.Flag = True
    Check "Flag", o.Flag, True
    Select Case o.Name
    Case "vn": o.Name = "case"
    End Select
    Check "Select Case", v.Name, "case"
End Sub

Private Sub ByRefs()
    Dim o As Object, a As Byte, b As Single, c As Currency, d As Decimal, e As LongLong, f As Date, g As Boolean
    Dim va As Variant, vb As Variant, s() As String, x As LateItem, y As LateItem, p As Object, q As Object, z(0 To 1) As LateItem
    Set o = New LateItem
    a = 1: b = 1.5: c = 2.5: d = 3: e = 4: f = 5
    o.Change a, b, c, d, e, f, g
    Check "ByRef", a & " " & b & " " & c & " " & d & " " & e & " " & CLng(f) & " " & g, "2 2.5 3.5 4 5 6 True"
    va = CDec(7): vb = CByte(9)
    o.Change vb, b, c, va, e, f, g
    Check "ByRef Variants", va, CDec(8): Check "ByRef Variants", vb, CByte(10)
    o.Change (a), (b), (c), (d), (e), (f), (g)
    Check "in parentheses", a & " " & d, "2 4"
    o.Change 1, 2, 3, 4, 5, 6, 7
    o.Name = "s": o.Fill s, 3
    Check "array", s(3) & UBound(s), "s33"
    Set x = o.Make("x"): Set y = o.Make("y")
    o.Swap x, y: Check "Swap", x.Name & y.Name, "yx"
    o.SwapAny x, y: Check "SwapAny", x.Name & y.Name, "xy"
    Set p = x: Set q = y
    o.Swap p, q: Check "Swap, Objects", p.Name & q.Name, "yx"
    o.SwapAny p, q: Check "SwapAny, Objects", p.Name & q.Name, "xy"
    Set va = x: Set vb = y
    o.Swap va, vb: Check "Swap, Variants", va.Name & vb.Name, "yx"
    o.SwapAny va, vb: Check "SwapAny, Variants", va.Name & vb.Name, "xy"
    Set z(0) = x: Set z(1) = y
    o.Swap z(0), z(1): Check "Swap, elements", z(0).Name & z(1).Name, "yx"
    o.SwapAny z(0), z(1): Check "SwapAny, elements", z(0).Name & z(1).Name, "xy"
    x.SwapAny z(0), z(1): Check "SwapAny, elements, class known", z(0).Name & z(1).Name, "yx"
    x.SwapAny x, y: Check "SwapAny, class known", x.Name & y.Name, "yx"
    x.Swap p, q: Check "Swap, class known", p.Name & q.Name, "yx"
End Sub

Private Sub HalfWay()
    Dim o As Object, p As Object, x As LateItem, i As Long, n As Long
    Set o = New LateItem
    On Error Resume Next
    For i = 1 To 20
        n = 0
        n = Len(o.Pair(o.Make("a"), "b" & i, "c"))
        Check "N", Err.Number, 13&: Err.Clear
        n = Len(o.Pair("a", o.Make("a"), 1))
        Check "A", Err.Number, 13&: Err.Clear
        n = Len(o.Pair(o.Make("t"), "b" & i))
        Check "too few", Err.Number, 449&: Err.Clear
        n = Len(o.Pair(o.Make("t"), "b" & i, 1, 2))
        Check "too many", Err.Number, 450&: Err.Clear
        n = Len(o.Pair(o.Make("t"), "b" & i, X:=2))
        Check "unknown name", Err.Number, 448&: Err.Clear
        n = Len(o.Make("a" & i).Nowhere(o.Make("t")))
        Check "unknown", Err.Number, 438&: Err.Clear
        o.Break "tx" & i, p
        Check "Break", Err.Number, CLng(1002 + Len(CStr(i))): Check "source", Err.Source, "LateItem"
        Check "text", Err.Description, "tx" & i: Err.Clear
        Set o.Mate = o.Parts
        Check "Mate", Err.Number, 13&: Err.Clear
        o.Swap o, o.Parts
        Check "Swap", Err.Number, 13&: Err.Clear
    Next
    Set x = o
    Set p = New Collection
    x.Swap x, p: Check "class known", Err.Number, 13&: Err.Clear
    Check "x", x Is o, True
    o.Mate.Name = "a": Check "Nothing", Err.Number, 91&: Err.Clear
    Set o = Nothing
    n = o.Total(1): Check "Nothing", Err.Number, 91&: Err.Clear
End Sub

Private Sub Indexes()
    Dim o As Object, v As Variant, a(0 To 2) As Variant, i As Integer, w As Variant, c As Collection, t As LateItem
    Set o = New LateItem
    o.Add 11: o.Add "two": o.Add o.Make("three")
    i = 1
    Check "o(1)", o(1), 11
    Check "o(i)", o(i), 11
    Check "o(i + 1)", o(i + 1), "two"
    Check "o(3)", o(3).Name, "three"
    Check "o(""x"")", o("x"), "<x>"
    Check "o!x", o!x, "<x>"
    o(5) = 6: Check "o(5) =", o.Name, "5=6"
    o!abc = 7: Check "o!abc =", o.Name, "abc=7"
    Set o(9) = o.Make("nine"): Check "Set o(9)", o(4).Name, "nine"
    Set v = o
    Check "v(1)", v(1), 11: Check "v(i)", v(i), 11: Check "v(3).Name", v(3).Name, "three"
    Check "v(""x"")", v("x"), "<x>": Check "v!x", v!x, "<x>"
    v(5) = 8: Check "v(5) =", v.Name, "5=8"
    v("q") = 9: Check "v(q) =", v.Name, "q=9"
    v!r = 10: Check "v!r =", v.Name, "r=10"
    Set v("ten") = v.Make("ten"): Check "Set v(ten)", v(5).Name, "ten"
    v(3).Name = "drei": Check "v(3).Name =", o(3).Name, "drei"
    ' objects in an array in a Variant
    Set a(0) = o: a(1) = Array(o, 5): a(2) = 3
    w = a
    Check "w(0)(1)", w(0)(1), 11: Check "w(1)(0)(2)", w(1)(0)(2), "two": Check "w(1)(1)", w(1)(1), 5
    Check "w(0).Parts(2)", w(0).Parts(2), "two"
    w(0)(7) = 1: Check "w(0)(7) =", o.Name, "7=1"
    w(1)(0).Name = "deep": Check "w(1)(0).Name =", o.Name, "deep"
    w(1)(1) = 6: Check "w(1)(1) =", w(1)(1), 6
    Set c = New Collection: c.Add o, "o": c.Add w, "w"
    Set v = c
    Check "v(o)(1)", v("o")(1), 11: Check "v!o(1)", v!o(1), 11
    Check "v(w)(0)(2)", v("w")(0)(2), "two": Check "v(2)(1)(1)", v(2)(1)(1), 6
    Check "c(2)(0)(1)", c(2)(0)(1), 11
    Set t = o: Check "t(2)", t(2), "two": Check "t(3)", t(3).Name, "drei"
    On Error Resume Next
    i = v(99): Check "v(99)", Err.Number, 9&: Err.Clear
    v("w")(1) = 3: Check "a copy", Err.Number, 451&: Err.Clear
    w = 5: i = w(1): Check "5(1)", Err.Number, 13&: Err.Clear
    Set w = Nothing: i = w(1): Check "Nothing(1)", Err.Number, 91&: Err.Clear
End Sub

Private Sub Withs()
    Dim o As Object, v As Variant
    Set o = New LateItem
    With o
        .Name = "w"
        .Add 1
        Check "With", .Name & .Parts.Count, "w1"
        With .Make("inner")
            .Name = .Name & "!"
            Check "With temporary", .Name, "inner!"
            Set v = .Make("v")
        End With
        Set o = Nothing
        Check "With holds", .Name, "w"
        Check "With !", !k, "<k>"
    End With
    With v
        .Name = "in v": .Parts.Add 5
        Set v = Nothing
        Check "With Variant", .Name & .Parts(1), "in v5"
    End With
    On Error Resume Next
    v = 5
    With v
        .Name = "x"
    End With
    Check "With 5", Err.Number <> 0, True
End Sub

Private Sub Loops()
    Dim o As Object, v As Variant, x As Variant, s As String, p As Object, t As LateItem, i As Long, y As Variant
    Set o = New LateItem
    For i = 1 To 3: o.Add o.Make("i" & i): Next
    For Each x In o: s = s & x.Name: Next
    Check "Object", s, "i1i2i3": s = ""
    For Each p In o: s = s & p.Name: Next
    Check "Object, Object", s, "i1i2i3": s = ""
    For Each t In o: s = s & t.Name: Next
    Check "Object, class", s, "i1i2i3": s = ""
    Set t = o
    For Each x In t: s = s & x.Name: Next
    Check "class", s, "i1i2i3": s = ""
    For Each x In o.Parts: s = s & x.Name: Next
    Check "Parts", s, "i1i2i3": s = ""
    Set v = o
    For Each x In v
        For Each y In v
            s = s & Right$(x.Name, 1) & Right$(y.Name, 1) & " "
            If y.Name = "i2" Then Exit For
        Next
    Next
    Check "Variant, twice", s, "11 12 21 22 31 32 ": s = ""
    For Each p In v: s = s & p.Name: Next
    Check "Variant, Object", s, "i1i2i3": s = ""
    v = Array(1, 2, 3)
    For i = 1 To 2
        For Each x In v
            If IsObject(x) Then s = s & x.Name Else s = s & x
        Next
        Set v = o
    Next
    Check "Variant, both", s, "123i1i2i3": s = ""
    For Each x In v.Parts: s = s & x.Name: Next
    Check "Variant.Parts", s, "i1i2i3": s = ""
    o.Data = Array("a", "b")
    For Each x In o.Data: s = s & x: Next
    Check "an array", s, "ab": s = ""
    For Each x In o.Make("e"): s = s & "?": Next
    Check "empty", s, ""
    For Each x In o.Make("e").Add(4).Add(5): s = s & x: Next
    Check "a temporary", s, "45": s = ""
    For Each x In o
        Set o = Nothing: Set v = Nothing: Set t = Nothing
        s = s & x.Name
    Next
    Check "held", s, "i1i2i3"
End Sub

Private Function FirstNamed(ByVal Name As String) As String
    Dim o As Object, x As Variant
    Set o = New LateItem
    o.Add(o.Make("a")).Add(o.Make("b")).Add o.Make("c")
    For Each x In o
        If x.Name = Name Then FirstNamed = x.Name: Exit Function
    Next
End Function

' An object seen through an interface is the same object: As Object finds the class's own members.
Private Sub Shapes()
    Dim t As LateItem, s As LateShape, o As Object, v As Variant
    Set t = New LateItem: t.Name = "shape"
    Set s = t: s.Size = 3
    Set o = s
    Check "own member", o.Name, "shape"
    Check "Is", (o Is t) And (o Is s) And (s Is t), True
    Set v = s: Check "Variant", v.Name, "shape"
    Set s = Nothing: Set s = o: Check "back", s.Area, 9#
    Set s = v: Check "back from a Variant", s.Size, 3#
    Check "argument", o.Pair(s, "", 0), "LateItem,,0"
    TakeShape o, 9: TakeShape v, 9
    TakeShape t.Make("y"), 0
    Set o = New LateShape: o.Size = 4: Check "the interface's own class", o.Size + o.Area, 0#
End Sub

Private Sub TakeShape(ByVal S As LateShape, ByVal Area As Double)
    Check "TakeShape", S.Area, Area
End Sub

Private Sub Names()
    Dim o As Object, n As String, v As Variant, a As Long
    Set o = New LateItem
    n = "Name"
    CallByName o, n, VbLet, "by name": Check "Let, Get", CallByName(o, "name", VbGet), "by name"
    Set v = CallByName(o, "Make", VbMethod, "m"): Check "Method", v.Name, "m"
    CallByName o, "Mate", VbSet, v: Check "Set", o.Mate Is v, True
    Check "Total", CallByName(o, "Total", VbMethod, 1, 2, 3), 6&
    Check "Mid", Mid$(CallByName(o, "Name", VbGet), 4), "name"
    On Error Resume Next
    a = CallByName(o, "Secret", VbMethod): Check "Secret", Err.Number, 438&: Err.Clear
    a = CallByName(Nothing, "Name", VbGet): Check "Nothing", Err.Number, 5&: Err.Clear
    a = CallByName(o, "Pair", VbMethod, 1): Check "Pair", Err.Number <> 0, True: Err.Clear
End Sub

' As Object beside classes that are known.
Private Sub Typed()
    Dim a() As Object, t As LateItem, o As Object, i As Long, c As New Collection, d As Object
    ReDim a(1 To 3)
    For i = 1 To 3: Set t = New LateItem: t.Name = "a" & i: Set a(i) = t: Next
    ReDim Preserve a(1 To 4)
    Check "a(2)", a(2).Name, "a2": Check "a(4)", a(4) Is Nothing, True
    a(2).Name = a(1).Name & a(3).Name: Check "a(2) =", a(2).Name, "a1a3"
    Set o = Given(a(1)): Check "Given", o.Name, "a1"
    Set t = Given(a(3)): Check "Given, class", t.Name, "a3"
    c.Add o: Set o = c: Check "Collection", o(1).Name, "a1": Check "Collection.Count", o.Count, 1^
    Check "IIf", IIf(True, a(1), a(3)).Name, "a1"
    Set d = Nothing: Check "Is Nothing", d Is Nothing, True
    Check "IsObject", IsObject(o), True: Check "VarType", TypeName(d), "Nothing"
    On Error Resume Next
    Set t = o: Check "wrong class", Err.Number, 13&: Err.Clear
    Set o = Given(5): Check "no object", Err.Number, 424&: Err.Clear
End Sub

Private Function Given(ByVal V As Variant) As Object
    Set Given = V
End Function

Private Sub Threads()
    Dim o As Object, w As LateItem, t(1 To 6) As Thread, i As Long, c As Object
    Set o = New LateItem
    Set w = New LateItem
    For i = 1 To 6
        If i Mod 2 = 0 Then Set c = o Else Set c = New LateOther
        Set t(i) = CallNew w.Work(20000, c)
    Next
    For i = 1 To 6
        t(i).Wait
        Check "thread " & i, t(i).Result, IIf(i Mod 2 = 0, 200030000, 400060000)
    Next
End Sub
