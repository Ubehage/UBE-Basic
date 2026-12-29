Attribute VB_Name = "ClientMain"
Option Explicit
#If Far Then
Private Const PARTS As String = "UbeFar"             ' (tests/step8/server: the same as an ActiveX EXE)
#Else
Private Const PARTS As String = "UbeParts"
#End If

' Uses the classes of UbeParts.dll as a VB6 program uses an ActiveX DLL.
Private mBad As Long, mCount As Long

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    mCount = mCount + 1
    If CStr(Got) <> CStr(Wanted) Then
        mBad = mBad + 1
        Console.WriteLine "WRONG " & What & ": got <" & Got & ">, wanted <" & Wanted & ">"
    End If
End Sub

Sub Main()
    Console.Show
    Dim part As Variant
    For Each part In Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10)
        On Error Resume Next
        Err.Clear
        Select Case part
            Case 1: Values
            Case 2: Calls
            Case 3: Faults
            Case 4: Objects
            Case 5: EventsPart
            Case 6: Lists
            Case 7: Late
            Case 8: Judging
            Case 9: Forms
            Case 10: Records
        End Select
        If Err.Number <> 0 Then mBad = mBad + 1: Console.WriteLine "WRONG part " & part & ": error " & Err.Number & " " & Err.Description
        On Error GoTo 0
        Console.WriteLine "part " & part & " done"
    Next
    Check "gauges left", Gauges, 0
    Console.WriteLine mCount & " checks, " & mBad & " wrong"
End Sub

Private Sub Values()
    Dim g As Gauge, h As New Gauge
    Set g = New Gauge
    Check "Sub Main ran once", Started, 1
    Check "gauges", Gauges, 1
    Check "Twice", Twice(2.5), 5
    g.Label = "Oil " & ChrW$(8364)
    Check "Label", g.Label, "Oil " & ChrW$(8364)
    g = 12
    Check "Value", g.Value, 12
    Check "Value by default", g, 12
    Check "Color", g.Color, gcGreen
    g.Color = gcBlue
    Check "Color set", g.Color, 7
    g.Item(3) = 1.5
    Check "Item", g.Item(3) + g.Item(4), 1.5
    g.Tag = "text"
    Check "Tag", g.Tag, "text"
    Set g.Tag = h
    Check "Tag is an object", IsObject(g.Tag), True
    Set g.Tag = Nothing
    Check "TypeName", TypeName(g), "Gauge"
End Sub

Private Sub Calls()
    Dim g As New Gauge, a As Long, b As Long, s As String, n() As Long
    a = 1: b = 2
    g.Swap a, b
    Check "Swap", a & " " & b, "2 1"
    s = "abc"
    g.Upper s
    Check "Upper", s, "ABC"
    Check "Sum", g.Sum(1, 2.5, "3"), 6.5
    Check "Sum of none", g.Sum(), 0
    Check "Greet", g.Greet, "Hello world."
    Check "Greet 2", g.Greet("Ube", 2), "Hello Ube.Hello Ube."
    Check "Greet 3", g.Greet(Extra:="!", Times:=1), "Hello world. !"
    Check "Kinds", g.Kinds(200, -5, 1.5, 12.3456, #2/3/2024 4:05:00 AM#, True), "200|-5|1.5|12.3456|2024-02-03 04:05|True"
    Check "BigOne", g.BigOne(5000000000^), "10000000000"
    n = g.Numbers(5)
    Check "Numbers", UBound(n) & " " & n(4), "4 16"
    Check "AddUp", g.AddUp(n), 30
    Check "AddUp wrote", n(0), -1
End Sub

Private Sub Faults()
    Dim g As New Gauge
    On Error Resume Next
    g.Fail 5
    Check "Fail 5", Err.Number & " " & Err.Source & " " & Err.Description, "5 Gauge Failed with 5"
    Err.Clear
    g.Fail vbObjectError + 700
    Check "Fail own", Err.Number - vbObjectError & " " & Err.Description, "700 Failed with " & (vbObjectError + 700)
    Err.Clear
    g.Item(77) = 1
    Check "subscript", Err.Number, 9
    Err.Clear
End Sub

Private Sub Objects()
    Dim g As New Gauge, t As Gauge, b As New Box, s As Figure, c As New Circle, o As Object
    g.Label = "A": g.Value = 4
    Set t = g.Twin
    Check "Twin", t.Label & t.Value, "A28"
    Check "SameAs other", g.SameAs(t), False
    Check "SameAs self", g.SameAs(g), True
    b.Side = 3
    Set s = b
    Check "Box as Figure", s.Area, 9
    s.Grow 2
    Check "Box grown", b.Side, 6
    Check "AsFigure", b.AsFigure.Area, 36
    Check "AreaOf box", g.AreaOf(b), 36
    c.Radius = 2
    Check "AreaOf the client's own class", g.AreaOf(c), 12
    Set o = g
    Check "o Is g", o Is g, True
    Set t = o
    Check "back", t Is g, True
    Check "TypeOf", TypeOf b Is Figure, True
    Check "not TypeOf", TypeOf g Is Figure, False
End Sub

Private Sub EventsPart()
    Dim x As New Listener, g As New Gauge
    Set x.Source = g
    g.Value = 5
    x.Refuse = True
    g.Value = 6
    Set x.Source = Nothing
    g.Value = 7
    Check "events", x.Notes, "[asking to 5][changed 0 5][asking to 6]"
    Check "value", g.Value, 7
End Sub

Private Sub Lists()
    Dim s As New Shelf, g As New Gauge, v As Variant, t As String
    s.Add 5
    s.Add "six", "k"
    g.Label = "G"
    s.Add g
    Check "Count", s.Count, 3
    Check "Item by default", s(1), 5
    Check "Item by key", s("k"), "six"
    Check "Item object", s(3).Label, "G"
    Check "Pick", s.Pick(3).Label, "G"
    Check "Pick is g", s.Pick(3) Is g, True
    For Each v In s
        If IsObject(v) Then t = t & "(" & v.Label & ")" Else t = t & v & ","
    Next
    Check "For Each", t, "5,six,(G)"
    On Error Resume Next
    s.Add 1, "k"
    Check "key twice", Err.Number, 457
    Err.Clear
End Sub

Private Sub Forms()
    Dim d As New Dialogs, t As Double
    Check "Ask", d.Ask, "typed True"
    d.ShowPanel "from the client"
    t = Timer
    Do While Timer < t + 1.5: DoEvents: Loop
    Check "PanelText", d.PanelText, "from the client/typed/1"
    d.ClosePanel
    Check "Ask again", d.Ask, "typed True"
End Sub

Private Sub Judging()
    Dim j As New Judge, c As New Circle, d As New Circle, b As New Box, f As Figure, s As New Shelf
    c.Radius = 2: d.Radius = 3: b.Side = 4
    Check "AreaIn circle", j.AreaIn(c), "Circle 12 True"
    Check "AreaIn box", j.AreaIn(b), "Box 16 True"
    Check "AreaOfObject", j.AreaOfObject(c), 12
    Check "AreaOfObject of a Shelf", j.AreaOfObject(s), -1
    Check "Same", j.Same(c, c), True
    Check "not Same", j.Same(c, d), False
    Check "Same box", j.Same(b, b), True
    Check "RadiusOf", j.RadiusOf(c), 2
    Check "TitleOf", j.TitleOf(c), "circle 2"
    Check "TitleOf box", j.TitleOf(b), "none"
    j.Keep c
    Check "KeptAre", j.KeptAre, "Circle Circle True"
    Check "KeptFigure", j.KeptFigure Is c, True
    Check "KeptValue", j.KeptValue Is c, True
    Check "KeptObject", j.KeptObject Is c, True
    Set f = d
    j.Exchange f
    Check "Exchange gave", f Is c, True
    Check "Exchange took", j.KeptFigure Is d, True
    j.Keep b
    Check "Kept box", j.KeptAre & " " & (j.KeptObject Is b), "Box Box True True"
    j.Keep Nothing
    Check "Kept nothing", j.KeptFigure Is Nothing, True
    s.Add b: s.Add d
    Check "TotalOf", j.TotalOf(s), 43
    Dim l As New Collection, m As Collection, v As Variant, t As String
    l.Add b: l.Add d
    Check "GrowAll", j.GrowAll(l) & " " & b.Side & " " & d.Radius, "2 8 6"
    Set m = j.NewList(4)
    Check "NewList", m.Count & " " & m(3) & " " & m("k2"), "4 9 4"
    m.Add "x", , 1: m.Remove "k1"
    For Each v In m: t = t & v & ",": Next
    Check "changed list", t, "x,4,9,16,"
    Check "Describe", j.Describe(m) & " " & j.Describe(5), "4 x no list"
    Check "Echo own", j.Echo(l) Is l, True
    Check "Echo reached", l.Count & l(3), "3echoed"
    Set v = j.NewList(2)
    Check "TypeName", TypeName(v) & " " & (TypeOf v Is Collection), "Collection True"
    Set m = v
    Check "from a Variant", m.Count, 2
    Check "Is", m Is v, True
    On Error Resume Next
    t = m("none")
    Check "no such key", Err.Number, 5
    Err.Clear
    Check "AreaIn of a Shelf", j.AreaIn(s), ""
    Check "error", Err.Number, 13
    Err.Clear
End Sub

Private Sub Records()
    Dim f As New Files, p As Person, q As Person, s() As String, i As Long, before As String
    Const WHOLE As String = "|Main St 7 Ålborg|a,,ccc,|12 3|2.5|onetwo|x|12345678901234567890.5|inside|2001"
    p = f.Make("Bo")
    Check "made", p.FullName & p.Home.Town & p.Home.Number & p.Nicks(3) & p.Grid(1, 2) & p.Marks(2) & UBound(p.Words) & p.Words(2), "BoÅlborg7ccc122.52two"
    Check "made more", p.Extra(1) & p.Exact & p.Thing.Label & Year(p.Born) & p.Active, "x12345678901234567890.5inside2001True"
    Check "tell", f.Tell(p), "True|Bo" & WHOLE
    f.Kept = p
    f.Change p
    Check "changed", p.FullName & "," & p.Home.Town & "," & p.Nicks(1) & p.Nicks(2) & p.Nicks(3) & "," & UBound(p.Words) & p.Words(3), "Bo changed,,anewccc,3three"
    Check "changed more", (p.Thing Is Nothing) & p.Extra & p.Grid(1, 2), "Truetext12"
    q = f.Kept
    Check "kept", f.Tell(q), "True|Bo" & WHOLE
    Check "gauges in Types", Gauges, 1
    On Error Resume Next
    f.Break q
    Check "Break", Err.Number & " " & Err.Description & " " & q.FullName, "1234 Broken with Ålborg Bo"
    On Error GoTo 0
    Dim none As Person
    f.Kept = none: q = f.Kept
    Check "empty", q.FullName & q.Home.Number & IsEmpty(q.Extra) & (q.Thing Is Nothing), "0TrueTrue"
    p = none
    Check "gauges after", Gauges, 0
    ReDim s(2 To 3): s(2) = "x": s(3) = "y"
    f.Lines = s
    s(2) = "z"
    Check "Lines", LBound(f.Lines) & Join(f.Lines, "-"), "2x-y"
    For i = 1 To 20000
        p = f.Make("n" & i)
        f.Change p
        f.Kept = p
    Next
    Check "many", f.Kept.FullName, "n20000 changed"
End Sub

Private Sub Late()
    Dim o As Object, a As Variant
    Set o = CreateObject(PARTS & ".Gauge")
    o.Label = "late"
    o.Value = 3
    Check "late", o.Label & o.Value, "late3"
    a = 5
    Check "late Greet", o.Greet(Times:=2), "Hello world.Hello world."
    Check "late Sum", o.Sum(1, 2, 3), 6
    o.Item(2) = 9
    Check "late Item", o.Item(2), 9
    On Error Resume Next
    o.Nope
    Check "late unknown", Err.Number, 438
    Err.Clear
End Sub
