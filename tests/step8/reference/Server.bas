Attribute VB_Name = "Server"
Option Explicit
' Every kind of argument, event and callback with an object of a type library (UbeServer.cs). Expected: Server.txt.
Public Sub Say(ByVal Text As String)
    Console.WriteLine Text
End Sub

Function Main() As Long
    Console.Show
    If Command$ <> "" Then
        Dim h As New Handler
        h.Mode = Val(Command$)
        Set h.Source = New Thing
        h.Source.Fire
        Say "not reached"
        Exit Function
    End If
    Values
    Arrays
    Errors
    Objects
    Callbacks
    Events
    Many
End Function

Private Sub Values()
    Dim t As New Thing, a As String, b As String
    a = "one": b = "zwei " & ChrW$(&H416)
    t.Swap a, b
    Say Len(a) & " " & AscW(Right$(a, 1)) & " " & b
    a = "": t.Swap a, b: Say "[" & b & "]"
    Dim l As Long, i As Integer, d As Double, o As Boolean, y As Byte, e As Date, c As Currency, h As LongLong, s As Single, m As Decimal
    l = 21: i = -5: d = 1.25: y = 100: e = #12/31/1999#: c = 12.3456@: h = 5000000000^: s = 0.5: m = CDec("12345678901234567890.5")
    t.Twice l, i, d, o, y, e, c, h, s, m
    Say l & " " & i & " " & d & " " & o & " " & y & " " & Format$(e, "yyyy-mm-dd") & " " & c & " " & h & " " & s & " " & m
    Say t(1) & " " & t.Item(2)
    t(1) = "eins": Say t(1)
    Say t.Defaults & " | " & t.Defaults(1) & " | " & t.Defaults(, "b") & " | " & t.Defaults(2, , "c") & " | " & t.Defaults(b:="named")
    Dim p As Spot, r As Area
    p.X = 3: p.Y = 4
    t.MoveSpot p, 10
    r = t.MakeArea(p)
    Say p.X & " " & p.Y & " " & r.A & " " & r.W & " " & r.Corner.X & " " & r.Corner.Y & " " & r.Last & " " & LenB(r)
    Say t.Next(Color_Red) & " " & t.Next(Color_Green) & " " & UbeServer.Color.Color_Blue
    Say t.Big(41) & " " & t.Huge(5000000000^) & " " & t.Small(5) & " " & t.Name
    Say t.Rest("none") & " " & t.Rest("two", 1, "last")
    Dim v As Variant
    t.Change v: Say v
    v = 5: t.Change v: Say v
    v = 5.5@: t.Change v: Say v
    v = Now: t.Change v: Say v
    v = CDec(1): t.Change v: Say v
    v = Null: t.Change v: Say v
    v = t.Echo(7000000000^): Say TypeName(v) & " " & v
    v = t.Echo(Array(1, "x", 2.5)): Say TypeName(v) & " " & v(1)
    v = t.Echo(Null): Say TypeName(v)
    Set t.Kept = t.Child("kept"): Say t.Kept.Name: Set t.Kept = Nothing
End Sub

Private Sub Arrays()
    Dim t As New Thing, a() As Long, s() As String
    ReDim a(0 To 2)
    a(0) = 1: a(1) = 2: a(2) = 3
    Say t.Sum(a) & " " & a(0)
    s = t.Words("a b c")
    Say UBound(s) & " " & s(2)
    t.Grow s
    Say UBound(s) & " " & s(3)
    Dim v As Variant
    For Each v In t
        s(0) = s(0) & "," & v
    Next
    Say s(0)
End Sub

Private Sub Errors()
    Dim t As New Thing
    On Error Resume Next
    t.Fail 9, "nine": Say Err.Number & " " & Err.Description & " | " & Err.Source
    Err.Clear
    t.Fail 1234, "own text": Say Err.Number & " " & Err.Description
    Err.Clear
    Say t(77): Say Err.Number & " " & Err.Description
    Err.Clear
    Set t = Nothing
    Dim n As IThing
    Say n.Name: Say "error " & Err.Number
End Sub

Private Sub Objects()
    Dim t As New Thing, k As IThing, o As Object, s As String, v As Variant
    Set k = t.Child("kid")
    Say k.Name & " " & (k Is t) & " " & TypeName(k) & " " & (TypeOf k Is Thing) & " " & (TypeOf k Is ICallback)
    t.Give k, s, v
    Say k.Name & " " & s & " " & TypeName(v) & " " & v(1)
    Set o = k
    Say o.Name & " " & (o Is k) & " " & o.Defaults(3)
End Sub

Private Sub Callbacks()
    Dim t As New Thing, h As Handler, c As ICallback, o As Object, back As Handler, s As String, part As Variant
    Set h = New Handler
    Set c = h
    c.Name = "nam"
    For Each part In Split(t.Call(h), "|")
        Say "  " & part
    Next
    Say t.CallPlain(h)
    Say t.CallById(c)
    Say (c Is h) & " " & (TypeOf c Is Handler) & " " & (TypeOf h Is ICallback) & " " & (TypeOf h Is IPlain) & " " & (TypeOf h Is IThing) & " " & TypeName(c)
    Set o = c
    o.Mode = 5
    Set back = c
    Say back.Mode & " " & (back Is h)
    Set t.Kept = h
    Set back = t.Kept
    Say (back Is h) & " " & TypeName(t.Kept)
    Set c.Friend = Nothing
    On Error Resume Next
    c.Fail 11
    Say Err.Number & " " & Err.Description
    On Error GoTo 0
    Set t.Kept = Nothing
    Set h = Nothing: Set back = Nothing: Set o = Nothing
    t.Collect
    Say "only c"
    Set c = Nothing
End Sub

Private Sub Events()
    Dim h As New Handler, t As Thing
    Set t = New Thing
    Set h.Source = t
    t.Fire
    Set h.Source = Nothing
    t.Fire
    Say "quiet"
End Sub

Private Sub Many()
    Dim t As New Thing, i As Long, a() As Long, h As Handler, s As String
    Set h = New Handler
    ReDim a(0 To 9)
    For i = 1 To 20000
        s = t.Echo("text" & i)
        If t.Sum(a) < 0 Then Exit For
        a(0) = 0
        s = t.CallPlain(h)
    Next
    t.Collect
    Set t = Nothing
    Set h = Nothing
    Say "many"
End Sub
