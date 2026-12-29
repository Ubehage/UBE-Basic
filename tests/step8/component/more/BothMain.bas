Attribute VB_Name = "BothMain"
Option Explicit

' Uses two components, of which one uses the other.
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
    Work
    Check "gauges left", UbeParts.Gauges, 0
    Console.WriteLine mCount & " checks, " & mBad & " wrong"
End Sub

Private Sub Work()
    Dim m As New UbeMore.Meter, g As UbeParts.Gauge, h As New Hearer, f As UbeParts.Figure, d As UbeMore.Disc, b As UbeParts.Box, x As New UbeParts.Files
    Check "own needle", m.Needle.Label, "own"
    Set h.Source = m
    m.Needle.Value = 4
    Set g = New UbeParts.Gauge
    g.Label = "mine"
    Set m.Needle = g
    Check "same needle", m.Needle Is g, True
    g.Value = 10
    g.Value = 7
    Check "heard", h.Heard, "[own 4 4][mine 10 10][mine 7 -3]"
    Set f = m.NewFigure("box")
    Check "box", TypeName(f) & " " & m.AreaOf(f) & " " & f.Area, "Box 9 9"
    Set b = f
    b.Side = 4
    Check "box side", m.AreaOf(b), 16
    Set f = m.NewFigure("disc")
    f.Grow 2
    Set d = f
    Check "disc", TypeName(f) & " " & d.Radius & " " & m.AreaOf(d), "Disc 4 48"
    Check "person", Left$(m.PersonFrom(x, "Ann"), 26), "True|Ann|Main St 7 here|a,"
    On Error Resume Next
    Check "Nothing", m.AreaOf(Nothing), ""
    Check "Nothing's error", Err.Number, 91
    Err.Clear
    m.Fail
    Check "error", Err.Number & " " & Err.Description & " " & Err.Source, "9 Failed with 9 Gauge"
End Sub
