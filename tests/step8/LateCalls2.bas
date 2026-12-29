Attribute VB_Name = "LateCalls2"
' Late binding, second part: properties, default members, results, errors, For Each, CallByName.
Option Explicit

Public Sub Rest(t As LateThing, o As Object, v As Variant)
    Dim X As Variant, c As Collection, n As Object, e As Variant, p As Object, l As Long, va As Variant, t2 As LateThing
    Dim it As Variant, s As String, io As Object, itt As LateThing
    AppendReport
    On Error Resume Next
    Note "properties"
    Err.Clear: o.Name = "abc": R "o.Name = ""abc""", t.Name
    Err.Clear: o.Name = 12: R "o.Name = 12", t.Name
    Err.Clear: X = Empty: X = o.Name: R "o.Name", X
    Err.Clear: X = Empty: X = o.Name(): R "o.Name()", X
    Err.Clear: X = Empty: X = o.Name(1): R "o.Name(1)", X
    Err.Clear: o.Number = "12": R "o.Number = ""12""", t.Number
    Err.Clear: o.Number = "x": R "o.Number = ""x""", t.Number
    Err.Clear: o.Number = 3.5: R "o.Number = 3.5", t.Number
    Err.Clear: Set o.Number = t: R "Set o.Number = t", t.Number
    Err.Clear: o.Cell(3) = 5: R "o.Cell(3) = 5", t.Cell(3)
    Err.Clear: X = Empty: X = o.Cell(3): R "o.Cell(3)", X
    Err.Clear: X = Empty: X = o.Cell(12): R "o.Cell(12)", X
    Err.Clear: o.Cell = 5: R "o.Cell = 5", "done"
    Err.Clear: o.Cell(1, 2) = 5: R "o.Cell(1, 2) = 5", "done"
    Err.Clear: o.Cell(I:=4) = 6: R "o.Cell(I:=4) = 6", t.Cell(4)
    Err.Clear: o.ReadOnly = 5: R "o.ReadOnly = 5", "done"
    Err.Clear: X = Empty: X = o.WriteOnly: R "o.WriteOnly", X
    Err.Clear: o.WriteOnly = 5: R "o.WriteOnly = 5", "done"
    Err.Clear: Set o.OnlySet = t: R "Set o.OnlySet = t", "done"
    Err.Clear: o.OnlySet = t: R "o.OnlySet = t", "done"
    Err.Clear: Set o.OnlySet = 5: R "Set o.OnlySet = 5", "done"
    Err.Clear: o.Twice = 5: R "o.Twice = 5", "done"
    Err.Clear: o.Missing = 5: R "o.Missing = 5", "done"
    Err.Clear: Set o.Child = t: R "Set o.Child = t", TypeName(t.Child)
    Err.Clear: Set o.Child = Nothing: R "Set o.Child = Nothing", TypeName(t.Child)
    Set c = New Collection
    Err.Clear: Set o.Other = c: R "Set o.Other = c", TypeName(t.Other)
    Err.Clear: Set o.Any1 = c: R "Set o.Any1 = c", TypeName(t.Any1)
    Err.Clear: o.Any1 = 5: R "o.Any1 = 5", t.Any1
    t.Value = 42
    Err.Clear: o.Any1 = t: R "o.Any1 = t (default value)", t.Any1
    Err.Clear: o.Any1 = Array(1, 2): R "o.Any1 = Array(1, 2)", t.Any1
    Err.Clear: X = Empty: X = o.Any1(1): R "o.Any1(1) (an array in a Public Variant)", X
    Err.Clear: X = Empty: X = o.Arr(1): R "o.Arr(1) (function without parameters)", X
    Err.Clear: X = Empty: X = o.Arr()(1): R "o.Arr()(1)", X
    Err.Clear: X = Empty: X = o.LArr: R "o.LArr", X
    Err.Clear: X = Empty: X = o.LArr()(1): R "o.LArr()(1)", X

    Note "default members"
    t.Value = 42
    Err.Clear: X = Empty: X = o: R "X = o", X
    Err.Clear: X = Empty: X = o + 1: R "o + 1", X
    Err.Clear: X = Empty: X = v + 1: R "v + 1", X
    Err.Clear: X = Empty: X = "" & o: R """"" & o", X
    Err.Clear: X = Empty: X = CLng(o): R "CLng(o)", X
    Err.Clear: X = Empty: X = (o = 42): R "o = 42", X
    Err.Clear: X = Empty: X = (o = v): R "o = v", X
    Err.Clear: l = 0: l = o: R "l = o", l
    Err.Clear: s = "": s = o: R "s = o", s
    Err.Clear: X = Empty: If o Then X = "true": R "If o", X Else X = "false": R "If o", X
    Err.Clear: o = 7: R "o = 7", t.Value
    Err.Clear: X = Empty: X = o.Maker.Value: R "o.Maker.Value", X
    Err.Clear: o.Maker = 8: R "o.Maker = 8", t.Value
    Err.Clear: X = Empty: X = n + 1: R "Nothing + 1", X
    Err.Clear: n = 1: R "n = 1 (Nothing)", "done"
    Set p = c
    Err.Clear: X = Empty: X = p + 1: R "Object Collection + 1", X
    Err.Clear: X = Empty: X = p: R "X = p (Collection)", X
    Err.Clear: p = 1: R "p = 1 (Collection)", "done"
    c.Add "one", "k1": c.Add t, "k2"
    Err.Clear: X = Empty: X = p(1): R "p(1)", X
    Err.Clear: X = Empty: X = p("k1"): R "p(""k1"")", X
    Err.Clear: X = Empty: X = p!k1: R "p!k1", X
    Err.Clear: X = Empty: X = p.Count: R "p.Count", X
    Err.Clear: X = Empty: X = p(2).Name: R "p(2).Name", X
    Err.Clear: X = Empty: X = p.Item(2).Maker.Number: R "p.Item(2).Maker.Number", X
    Err.Clear: X = Empty: X = p(5): R "p(5)", X
    Err.Clear: X = Empty: X = p("zz"): R "p(""zz"")", X
    Err.Clear: p(1) = 5: R "p(1) = 5", "done"
    Err.Clear: p(2) = 55: R "p(2) = 55 (an item with a default)", t.Value
    Err.Clear: Set p(2) = t: R "Set p(2) = t", "done"
    Err.Clear: p.Add "three": R "p.Add ""three""", c.Count
    Err.Clear: p.Add Item:="four", Key:="k4": R "p.Add Item:=, Key:=", c.Count
    Err.Clear: p.Add Item:="z", Before:=1: R "p.Add Item:=, Before:=1", c(1)
    Err.Clear: p.Remove "zz": R "p.Remove ""zz""", "done"
    Err.Clear: p.Remove 1: R "p.Remove 1", c.Count
    Set va = c
    Err.Clear: X = Empty: X = va(1): R "va(1) (Collection in a Variant)", X
    Err.Clear: X = Empty: X = va!k1: R "va!k1", X
    Err.Clear: X = Empty: X = va(2).Name: R "va(2).Name", X
    Err.Clear: va(2) = 56: R "va(2) = 56", t.Value
    Set t.Child = c
    Err.Clear: X = Empty: X = o.Child(1): R "o.Child(1) (Object field)", X
    Err.Clear: X = Empty: X = o.Child!k1: R "o.Child!k1", X
    t.Value = c
    Err.Clear: X = Empty: X = o.Value(1): R "o.Value(1), Value holds a number", X
    Set t.Value = c
    Err.Clear: X = Empty: X = o.Value(1): R "o.Value(1), Value holds a Collection", X
    Err.Clear: X = Empty: X = o(1): R "o(1), default holds a Collection", X
    Err.Clear: X = Empty: X = o + 1: R "o + 1, default holds a Collection", X
    t.Value = 42

    Note "Set and results"
    Err.Clear: Set p = Nothing: Set p = o.Gets: R "Set p = o.Gets", p
    Err.Clear: Set p = Nothing: Set p = o.Twice(1): R "Set p = o.Twice(1)", p
    Err.Clear: Set t2 = Nothing: Set t2 = o.Gets: R "Set t2 = o.Gets", t2
    Err.Clear: Set t2 = Nothing: Set t2 = c: R "Set t2 = c", t2
    Set io = c
    Err.Clear: Set t2 = Nothing: Set t2 = io: R "Set t2 = io (a Collection)", t2
    Err.Clear: Set p = Nothing: Set p = va: R "Set p = va", p
    va = 5: Err.Clear: Set p = va: R "Set p = va (5)", p
    va = Empty: Err.Clear: Set p = va: R "Set p = va (Empty)", p
    Err.Clear: X = Empty: X = o.Gets: R "X = o.Gets", X
    t.Name = "": Err.Clear: o.Self("a").Self("b").Self("c").Nop: R "chain", t.Name
    Err.Clear: With o.Self("d"): .Name = .Name & "w": X = .Twice(6): End With: R "With", X: R "  Name", t.Name
    Err.Clear: X = Empty: X = o.Gets.Missing: R "o.Gets.Missing", X

    Note "errors in the member"
    Err.Clear: X = Empty: X = o.Fail(1000): Note "  source " & Err.Source: R "o.Fail(1000)", X
    Err.Clear: X = Empty: X = o.Fail(vbObjectError + 5): Note "  source " & Err.Source: R "o.Fail(vbObjectError + 5)", X
    Err.Clear: X = Empty: X = o.Fail(438): R "o.Fail(438)", X
    Err.Clear: X = Empty: X = o.Fail(13): R "o.Fail(13)", X
    Err.Clear: X = Empty: X = o.Fail(1): R "o.Fail(1)", X
    Err.Clear: X = Empty: X = o.Div(0): Note "  source " & Err.Source: R "o.Div(0)", X
    Err.Clear: X = Empty: X = o.Missing: Note "  source " & Err.Source: R "o.Missing", X

    Note "For Each"
    Set t.List = Nothing
    Err.Clear: X = "": For Each it In o: X = X & "x": Next: R "For Each in o, enumerator Nothing", X
    Set t.List = New Collection: t.List.Add 1: t.List.Add "b": t.List.Add t
    Err.Clear: X = "": For Each it In o: X = X & TypeName(it) & " ": Next: R "For Each in o", X
    Err.Clear: X = "": For Each it In v: X = X & TypeName(it) & " ": Next: R "For Each in v", X
    Err.Clear: X = "": For Each it In t: X = X & TypeName(it) & " ": Next: R "For Each in t", X
    R "  it after", it
    t.List.Remove 1: t.List.Remove 1
    Err.Clear: X = "": For Each io In o: X = X & io.Twice(2) & " ": Next: R "For Each io (Object)", X
    Err.Clear: X = "": For Each itt In o: X = X & itt.Twice(2) & " ": Next: R "For Each itt (LateThing)", X
    t.List.Add 5
    Err.Clear: X = "": For Each io In o: X = X & TypeName(io) & " ": Next: R "For Each io over 5", X
    Set p = New LatePlain
    Err.Clear: X = "": For Each it In p: X = X & "x": Next: R "For Each in an object without enumerator", X
    Set p = Nothing
    Err.Clear: X = "": For Each it In p: X = X & "x": Next: R "For Each in Nothing", X
    Set p = New LatePlain
    Err.Clear: X = Empty: X = p + 1: R "object without default + 1", X
    Err.Clear: p = 1: R "object without default = 1", "done"
    Err.Clear: X = Empty: X = p(1): R "object without default (1)", X
    Err.Clear: X = Empty: X = (p = 1): R "object without default = 1 compared", X

    Note "CallByName"
    t.Number = 5
    Err.Clear: X = Empty: X = CallByName(o, "Twice", VbMethod, 5): R "Twice, VbMethod, 5", X
    Err.Clear: X = Empty: X = CallByName(o, "Twice", VbGet, 5): R "Twice, VbGet, 5", X
    Err.Clear: X = Empty: X = CallByName(o, "Number", VbGet): R "Number, VbGet", X
    Err.Clear: X = Empty: X = CallByName(o, "Number", VbMethod): R "Number, VbMethod", X
    Err.Clear: X = Empty: X = CallByName(o, "Number", 3): R "Number, 3", X
    Err.Clear: X = Empty: X = CallByName(o, "Cell", VbMethod, 3): R "Cell, VbMethod, 3", X
    Err.Clear: X = Empty: X = CallByName(o, "Number", VbLet, 9): R "Number, VbLet, 9", X: R "  Number", t.Number
    Err.Clear: X = Empty: X = CallByName(o, "Number", VbLet): R "Number, VbLet", X
    Err.Clear: X = Empty: X = CallByName(o, "Cell", VbLet, 2, 8): R "Cell, VbLet, 2, 8", X: R "  Cell(2)", t.Cell(2)
    Err.Clear: X = Empty: X = CallByName(o, "Child", VbSet, c): R "Child, VbSet, c", X: R "  Child", TypeName(t.Child)
    Err.Clear: X = Empty: X = CallByName(o, "Child", VbLet, c): R "Child, VbLet, c", X
    Err.Clear: X = Empty: X = CallByName(o, "Number", VbSet, c): R "Number, VbSet, c", X
    Err.Clear: X = Empty: X = CallByName(o, "Child", VbSet, 5): R "Child, VbSet, 5", X
    Err.Clear: X = Empty: X = CallByName(o, "", VbGet): R """"", VbGet", X
    Err.Clear: X = Empty: X = CallByName(o, "Zz", VbGet): R "Zz, VbGet", X
    Err.Clear: X = Empty: X = CallByName(o, "Number", 0): R "Number, 0", X
    Err.Clear: X = Empty: X = CallByName(o, "Number", 5): R "Number, 5", X
    Err.Clear: X = Empty: X = CallByName(Nothing, "Number", VbGet): R "Nothing", X
    Err.Clear: X = Empty: X = CallByName(o, "Nop", VbMethod): R "Nop, VbMethod", X
    Err.Clear: X = Empty: X = CallByName(o, "Fail", VbMethod, 1000): Note "  source " & Err.Source: R "Fail, 1000", X
    l = 1: Err.Clear: X = Empty: X = CallByName(o, "IncL", VbMethod, l): R "IncL l", l
    Err.Clear: X = Empty: X = CallByName(t, "Opt", VbMethod, 1, , "q"): R "Opt 1, , ""q""", X
    CloseReport
End Sub
