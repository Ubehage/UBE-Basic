Attribute VB_Name = "TypeInVariant"
Option Explicit
Private Type Inner
    B As Long
    S As String
    F As String * 5
End Type
Private Type Outer
    A As Long
    Name As String
    I As Inner
    Fix(1 To 3) As Long
    Two(0 To 1, 1 To 2) As Integer
    Dyn() As Double
    List() As Inner
    V As Variant
    C As Collection
    When As Date
    Flag As Boolean
    By As Byte
    Dec As Decimal
End Type
Private Type Other
    A As Long
End Type
Private Fails As Long

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Want As Variant)
    If VarType(Got) <> VarType(Want) Or CStr(Got) <> CStr(Want) Then
        Fails = Fails + 1
        Console.WriteLine "WRONG " & What & ": " & TypeName(Got) & " " & Got & ", not " & TypeName(Want) & " " & Want
    End If
End Sub

Private Function MakeOuter() As Outer
    MakeOuter.A = 7: MakeOuter.Name = "outer": MakeOuter.I.B = 8: MakeOuter.I.S = "in": MakeOuter.I.F = "abc"
    MakeOuter.Fix(1) = 11: MakeOuter.Fix(3) = 13: MakeOuter.Two(1, 2) = 12
    ReDim MakeOuter.Dyn(1 To 2): MakeOuter.Dyn(2) = 2.5
    ReDim MakeOuter.List(0 To 2): MakeOuter.List(1).S = "one"
    Set MakeOuter.C = New Collection
    MakeOuter.C.Add "x", "k"
    MakeOuter.V = Array(1, "two")
    MakeOuter.When = #2026-12-28#
    MakeOuter.Dec = CDec("1.5")
End Function

Private Function Err1(ByVal Which As Long, v As Variant) As Long
    Dim x As Variant
    On Error Resume Next
    Select Case Which
    Case 1: x = v.Nothere
    Case 2: v.Nothere = 1
    Case 3: x = v.A(1)
    Case 4: v.By = 300
    Case 5: x = v.Fix(4)
    Case 6: v.Fix = Array(1)
    Case 7: Set v.A = Nothing
    Case 8: v.A
    Case 9: v.A = "abc"
    Case 10: v.I = 5
    Case 11: x = v.Dyn(9)
    Case 12: Set v.C = New Collection
    End Select
    Err1 = Err.Number
End Function

Private Sub Params(ParamArray P() As Variant)
    Check "P(0).A", P(0).A, 7&
    P(0).A = 70
    P(1).Name = "changed"
    Check "P(1).Name", P(1).Name, "changed"
End Sub

Private Sub ByRefV(v As Variant)
    v.I.S = "by ref"
    v.Fix(2) = v.Fix(2) + 5
End Sub

Private G As Variant

Private Function Clears() As Long
    G = Empty
    Clears = 99
End Function

Private Function Grows() As Long
    G.A = 1000
    Grows = 5
End Function

Sub Main()
    Dim v As Variant, o As Outer, w As Variant, x As Variant, i As Long, n As Long, t As Other
    Console.Show
    o = MakeOuter()
    v = o
    Check "v.A", v.A, 7&
    Check "v.Name", v.Name, "outer"
    Check "v.I.B", v.I.B, 8&
    Check "v.I.F", v.I.F, "abc  "
    Check "v.Fix(3)", v.Fix(3), 13&
    Check "v.Two(1, 2)", v.Two(1, 2), 12
    Check "v.Dyn(2)", v.Dyn(2), 2.5
    Check "v.List(1).S", v.List(1).S, "one"
    Check "v.V(1)", v.V(1), "two"
    Check "v.C.Count", v.C.Count, 1^
    Check "v.C(1)", v.C(1), "x"
    Check "v.C!k", v.C!k, "x"
    Check "v.When", v.When, #2026-12-28#
    Check "v.Flag", v.Flag, False
    Check "v.Dec", v.Dec, CDec("1.5")
    v.A = 5: Check "Let A", v.A, 5&
    v.A = "6": Check "Let A text", v.A, 6&
    v.Name = "n" & v.A: Check "Let Name", v.Name, "n6"
    v.I.B = 80: Check "Let I.B", v.I.B, 80&
    v.I.F = "longer text": Check "Let F", v.I.F, "longe"
    v.Fix(2) = 22: Check "Let Fix(2)", v.Fix(2), 22&
    v.Two(0, 1) = -1: Check "Let Two", v.Two(0, 1), -1
    v.Dyn(1) = 1: Check "Let Dyn", v.Dyn(1), 1#
    v.List(2).S = "two": v.List(2).B = 2: Check "Let List", v.List(2).S & v.List(2).B, "two2"
    v.V(0) = "zero": Check "Let V(0)", v.V(0), "zero"
    v.V = 12: Check "Let V", v.V, 12
    v.Flag = 1: Check "Let Flag", v.Flag, True
    v.By = 200: Check "Let By", v.By, CByte(200)
    v.Dec = 3: Check "Let Dec", v.Dec, CDec(3)
    Set v.C = Nothing: Check "Set C", v.C Is Nothing, True
    Check "o is its own", o.A & o.Name & o.I.B, "7outer8"
    ' whole parts
    x = v.I: Check "x = v.I", x.S & x.B, "in80"
    x.S = "copy": Check "x is a copy", v.I.S, "in"
    v.I = x: Check "v.I = x", v.I.S, "copy"
    x = v.Fix: Check "x = v.Fix", LBound(x) & UBound(x) & x(2), "1322"
    x = v.Dyn: Check "x = v.Dyn", x(2), 2.5
    ' With
    With v
        .A = 41
        .I.S = "with"
        Check ".A", .A, 41&
        With .I
            .B = 42
            Check ".I .B", .B, 42&
        End With
        With .List(0)
            .S = "list"
        End With
        Check ".List", .List(0).S, "list"
        n = .Fix(1) + .A
    End With
    Check "n", n, 52&
    Check "after With", v.I.S & v.I.B & v.A, "with4241"
    ' in arrays and Collections
    w = Array(o, 2)
    w(0).A = 100: Check "w(0).A", w(0).A, 100&
    w(0).I.S = "deep": Check "w(0).I.S", w(0).I.S, "deep"
    Dim c As New Collection
    c.Add o
    Check "c(1).A", c(1).A, 7&
    For Each x In c
        Check "For Each", x.Name, "outer"
    Next
    Params o, v
    Check "ParamArray wrote", o.A & v.Name, "70changed"
    ByRefV v: Check "ByRefV", v.I.S & v.Fix(2), "by ref27"
    ByRefV o: Check "ByRefV typed", o.I.S & o.Fix(2), "by ref5"
    Check "F().A", MakeOuter().A, 7&
    ' LenB, TypeOf, TypeName
    Check "LenB", LenB(v), LenB(o)
    Check "Len", Len(v), Len(o)
    Check "Len text", Len(w(1)), 1^
    Check "TypeOf", TypeOf v Is Outer, True
    Check "TypeOf 2", TypeOf v Is Other, False
    Check "TypeOf 3", TypeOf w Is Other, False
    Check "TypeName", TypeName(v), "Outer"
    ' the value changes the Variant
    G = o
    G.A = Clears()
    Check "Clears", IsEmpty(G), True
    G = o
    G.I.B = Grows()
    Check "Grows", G.A & G.I.B, "10005"
    G = o
    With G
        .A = 1
        G = 5
        .A = 2
        Check "held", .A, 2&
    End With
    Check "G", G, 5
    ' the same place with two Types
    t.A = 3
    w = Array(o, t, o)
    For i = 0 To 2
        n = w(i).A
        If i = 1 Then Check "place 1", n, 3& Else Check "place", n, 70&
    Next
    ' errors
    v = o
    For i = 1 To 12
        Console.WriteLine i & ": " & Err1(i, v)
    Next
    Console.WriteLine "fails " & Fails
End Sub
