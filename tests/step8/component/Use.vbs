' Use.vbs [component]: UbeParts, or UbeFar (the same classes in an ActiveX EXE)
Dim bad, count, notes, part
part = "UbeParts": If WScript.Arguments.Count > 0 Then part = WScript.Arguments(0)
Sub Check(what, got, wanted)
    count = count + 1
    If CStr(got) <> CStr(wanted) Then bad = bad + 1: WScript.Echo "WRONG " & what & ": got <" & got & ">, wanted <" & wanted & ">"
End Sub
Class Ring
    Public Area
End Class
Sub G_Changed(o, n): notes = notes & "[changed " & o & " " & n & "]": End Sub
Sub G_Asking(q, c): notes = notes & "[asking " & q & "]": End Sub          ' (Script Host never gives an argument of an event back)
bad = 0
Dim g, h, s, v, t, a, b, n, x
Set g = CreateObject(part & ".Gauge")
Check "TypeName", TypeName(g), "Gauge"
g.Label = "Oil": Check "Label", g.Label, "Oil"
g.Value = 12: Check "Value", g.Value, 12
Check "default", g, 12
g.Item(3) = 1.5: Check "Item", g.Item(3), 1.5
g.Tag = "t": Check "Tag", g.Tag, "t"
Set g.Tag = g: Check "Tag object", g.Tag.Label, "Oil": g.Tag = 0
Check "Sum", g.Sum(1, 2.5, "3"), 6.5
Check "Greet", g.Greet(), "Hello world."
Check "Greet 2", g.Greet("Ube", 2, "!"), "Hello Ube.Hello Ube. !"
a = 1: b = "x"
Check "Kinds", g.Kinds(200, -5, 1.5, 12.25, #2/3/2024 4:05:00 AM#, True), "200|-5|1.5|12.25|2024-02-03 04:05|True"
n = g.Numbers(5): Check "Numbers", UBound(n) & "", "4"      ' (VBScript cannot read a Long out of an array)
Set h = g.Twin: Check "Twin", h.Label & h.Value, "Oil224"
Check "SameAs", g.SameAs(g), True
Check "SameAs other", g.SameAs(h), False
On Error Resume Next
g.Fail 5: Check "Fail", Err.Number & " " & Err.Source & " " & Err.Description, "5 Gauge Failed with 5": Err.Clear
g.Fail -2147220804: Check "Fail own", Err.Number & " " & Err.Description, "-2147220804 Failed with -2147220804": Err.Clear
g.Nope: Check "unknown", Err.Number, 438: Err.Clear
g.Item(77) = 1: Check "subscript", Err.Number, 9: Err.Clear
Set x = CreateObject(part & ".Figure"): Check "not creatable", Err.Number, 429: Err.Clear
On Error Goto 0
Set s = CreateObject(part & ".Shelf")
s.Add 5: s.Add "six", "k": s.Add g
Check "Count", s.Count, 3
Check "by key", s("k"), "six"
For Each v In s
    If IsObject(v) Then t = t & "(" & v.Label & ")" Else t = t & v & ","
Next
Check "For Each", t, "5,six,(Oil)"
Set b = CreateObject(part & ".Box")
b.Side = 3: Check "AreaOf", g.AreaOf(b), 9
' (an object in another process has one IDispatch, that of its class: there a script cannot see its other interfaces)
If part = "UbeParts" Then Check "AsFigure", b.AsFigure.Area, 9
WScript.ConnectObject g, "G_"
g.Value = 5
WScript.DisconnectObject g
g.Value = 7
Check "events", notes, "[asking to 5][changed 12 5]"
Set x = CreateObject(part & ".Tools"): Check "Started", x.Started, 1
WScript.Echo "VBScript: " & count & " checks, " & bad & " wrong"
