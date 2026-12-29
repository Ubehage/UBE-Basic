' A script with two components, of which one uses the other.
Dim m, g, f
Set m = CreateObject("UbeMore.Meter")
Set g = CreateObject("UbeParts.Gauge")
g.Label = "script"
Set m.Needle = g
Set f = m.NewFigure("disc")
WScript.Echo m.Needle.Label & " " & TypeName(m.Needle) & " " & TypeName(f) & " " & f.Area & " " & m.AreaOf(f)
