Attribute VB_Name = "M"
Option Explicit
Private Sub Say(ByVal s As String)
    Console.WriteLine s
End Sub
Sub Main()
    Dim u As User, x As TLeaf, b As TBase, o As Object, v As Variant, t As TOther, i As Long, c As New Collection
    Console.Show
    Set x = New TLeaf
    x.Tag = "one": x.Size = 3: x.Caption = "cap"
    Say x.Describe & " " & x.Describe("[") & " " & x.Log
    Set b = x
    Say b.Describe & " " & b.Tag & " " & (b Is x) & " " & TypeName(b)
    b.Size = 9: b.Tag = "two"
    Say x.Tag & x.Size & " " & x.Log
    Say (TypeOf b Is TLeaf) & (TypeOf b Is TMid) & (TypeOf b Is TBase) & (TypeOf b Is TOther) & (TypeOf b Is Object)
    Set u = New User
    Set u.L = x: Set u.B = b
    b.Tag = "three": b.Tag = "no": x.Poke 4
    Say u.Out & " " & x.Tag & x.Size & " count " & x.Count
    Set o = b
    o.Tag = "late": Say o.Tag & " " & o.Describe("(") & " " & o.Caption & " " & o.Count
    Say "default " & x & " " & o
    v = o: Say "v " & v
    Set v = b: Say v.Tag
    Set t = New TOther
    t.Tag = "t": Say t.Describe & t.Log
    Set b = t
    On Error Resume Next
    Set x = b: Say "Set x = b: " & Err.Number: Err.Clear
    Set u.L = Nothing
    Set u.B = t: Say "u.B = t " & Err.Number: Err.Clear
    Set o = t: Set u.L = o: Say "u.L = o " & Err.Number: Err.Clear
    Say o.Nothere: Say "nothere " & Err.Number: Err.Clear
    Say o.Kind: Say "friend late " & Err.Number: Err.Clear
    o.Resized: Say "friend late " & Err.Number: Err.Clear
    On Error GoTo 0
    Set v = Nothing: Set o = Nothing
    Set x = Nothing: Say TLog.TakeLog
    Set b = Nothing: Set t = Nothing: Set u = Nothing: Say TLog.TakeLog
    For i = 1 To 100000
        Set x = New TLeaf: x.Tag = "a" & i: x.Poke i: Set b = x
        If i Mod 1000 = 0 Then c.Add b: If TLog.TakeLog = "" Then Say "?"
    Next
    Say "end " & c.Count & " " & c(5).Tag
    ' Err keeps its texts through two Class_Terminate of one object
    On Error Resume Next
    For i = 1 To 1000
        Err.Raise 1000 + i, "source " & i, "text " & i
        Set x = New TLeaf
        Set x = Nothing
        If Err.Number <> 1000 + i Or Err.Source <> "source " & i Or Err.Description <> "text " & i Then Say "Err is lost": Exit For
    Next
    Say "Err " & Err.Number & " " & Err.Source & " " & Err.Description
End Sub
