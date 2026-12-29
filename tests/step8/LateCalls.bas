Attribute VB_Name = "LateCalls"
' Late binding: calls on Object and Variant (vb6-lang/00-foundations.md "Early and late binding, CallByName").
Option Explicit

Private Function Pass(X As Variant) As Variant
    Pass = X
End Function
Private Sub SetNothing(O As Object)
    Set O = Nothing
End Sub
Private Function Seen(ByVal S As String, ByVal V As Long) As Long
    Note "  worked out " & S
    Seen = V
End Function

Sub Main()
    Dim o As Object, v As Variant, X As Variant, t As LateThing, t2 As LateThing, p As Object
    Dim l As Long, i As Integer, b As Byte, d As Double, s As String, a() As Long, c As Collection, e As Variant
    Dim n As Object, u As Variant, dt As Date, cu As Currency, bo As Boolean, va As Variant
    OpenReport
    On Error Resume Next
    Set t = New LateThing
    Set o = t
    Set v = t

    Note "plain"
    Err.Clear: X = Empty: X = TypeName(o): R "TypeName(o)", X
    Err.Clear: X = Empty: X = VarType(o): R "VarType(o)", X
    Err.Clear: X = Empty: X = (o Is t): R "o Is t", X
    Err.Clear: X = Empty: X = (v Is t): R "v Is t", X
    Err.Clear: X = Empty: X = (v Is o): R "v Is o", X
    Err.Clear: X = Empty: X = (TypeOf o Is LateThing): R "TypeOf o Is LateThing", X
    Err.Clear: X = Empty: X = (TypeOf o Is Collection): R "TypeOf o Is Collection", X
    Err.Clear: X = Empty: X = (TypeOf v Is Object): R "TypeOf v Is Object", X
    Err.Clear: X = Empty: X = (TypeOf n Is LateThing): R "TypeOf Nothing Is LateThing", X
    Err.Clear: X = Empty: X = o.Twice(4): R "o.Twice(4)", X
    Err.Clear: X = Empty: X = v.Twice(4): R "v.Twice(4)", X
    Err.Clear: X = Empty: X = o.TWICE("4"): R "o.TWICE(""4"")", X
    Err.Clear: X = Empty: X = o.Twice(2.5): R "o.Twice(2.5)", X
    Err.Clear: X = Empty: X = o.TwiceI(40000): R "o.TwiceI(40000)", X
    Err.Clear: X = Empty: X = o.TwiceI(20000): R "o.TwiceI(20000)", X
    Err.Clear: X = Empty: X = o.TwiceD("1.5"): R "o.TwiceD(""1.5"")", X
    Err.Clear: X = Empty: X = o.Twice("x"): R "o.Twice(""x"")", X
    Err.Clear: X = Empty: X = o.Twice(Null): R "o.Twice(Null)", X
    Err.Clear: X = Empty: X = o.Twice(Empty): R "o.Twice(Empty)", X
    Err.Clear: X = Empty: X = o.Nop(): R "o.Nop()", X
    Err.Clear: o.Nop: R "o.Nop", "done"
    Err.Clear: o.Twice 3: R "o.Twice 3", "done"
    Err.Clear: X = Empty: X = o.Missing: R "o.Missing", X
    Err.Clear: X = Empty: X = o.Hidden: R "o.Hidden (Friend)", X
    Err.Clear: X = Empty: X = o.Inner: R "o.Inner (Private)", X
    Err.Clear: X = Empty: X = n.Twice(1): R "Nothing.Twice(1)", X
    Err.Clear: X = Empty: X = e.Twice(1): R "Empty.Twice(1)", X
    e = 5: Err.Clear: X = Empty: X = e.Twice(1): R "5.Twice(1)", X
    e = Null: Err.Clear: X = Empty: X = e.Twice(1): R "Null.Twice(1)", X
    Set e = Nothing: Err.Clear: X = Empty: X = e.Twice(1): R "Variant Nothing.Twice(1)", X

    Note "argument counts"
    Err.Clear: X = Empty: X = o.Twice(): R "o.Twice()", X
    Err.Clear: X = Empty: X = o.Twice(1, 2): R "o.Twice(1, 2)", X
    Err.Clear: X = Empty: X = o.Opt(1): R "o.Opt(1)", X
    Err.Clear: X = Empty: X = o.Opt(1, 2): R "o.Opt(1, 2)", X
    Err.Clear: X = Empty: X = o.Opt(1, , "z"): R "o.Opt(1, , ""z"")", X
    Err.Clear: X = Empty: X = o.Opt(1, , , 4): R "o.Opt(1, , , 4)", X
    Err.Clear: X = Empty: X = o.Opt(1, 2, 3, 4, 5): R "o.Opt(1,2,3,4,5)", X
    Err.Clear: X = Empty: X = o.Opt(, 2): R "o.Opt(, 2)", X
    Err.Clear: X = Empty: X = o.Opt(C:="n", A:=3): R "o.Opt(C:=""n"", A:=3)", X
    Err.Clear: X = Empty: X = o.Opt(3, C:="n"): R "o.Opt(3, C:=""n"")", X
    Err.Clear: X = Empty: X = o.Opt(3, Zz:="n"): R "o.Opt(3, Zz:=""n"")", X
    Err.Clear: X = Empty: X = o.Opt(3, A:=4): R "o.Opt(3, A:=4)", X
    Err.Clear: X = Empty: X = o.Opt(B:=4): R "o.Opt(B:=4)", X
    Err.Clear: X = Empty: X = o.Opt(C:=Seen("C", 1), A:=Seen("A", 2)): R "order of named", X
    Err.Clear: X = Empty: X = o.Opt(Seen("1st", 1), Seen("2nd", 2)): R "order", X
    Err.Clear: X = Empty: X = o.Many(1): R "o.Many(1)", X
    l = 7: Err.Clear: X = Empty: X = o.Many(1, l, "a", 2.5): R "o.Many(1, l, ""a"", 2.5)", X: R "  l", l
    va = 7: Err.Clear: X = Empty: X = o.Many(1, va, t): R "o.Many(1, va, t)", X: R "  va", va
    Err.Clear: X = Empty: X = o.Many(1, , 2): R "o.Many(1, , 2)", X
    Err.Clear: X = Empty: X = o.Many(A:=1): R "o.Many(A:=1)", X

    Note "ByRef"
    l = 1: Err.Clear: o.IncL l: R "o.IncL l", l
    i = 1: Err.Clear: o.IncL i: R "o.IncL i (Integer)", i
    l = 1: Err.Clear: o.IncI l: R "o.IncI l (Long)", l
    d = 1.5: Err.Clear: o.IncL d: R "o.IncL d (Double)", d
    s = "5": Err.Clear: o.IncL s: R "o.IncL s (String)", s
    va = 1: Err.Clear: o.IncL va: R "o.IncL va (Integer in Variant)", va
    va = 1&: Err.Clear: o.IncL va: R "o.IncL va (Long in Variant)", va
    va = 1: Err.Clear: o.IncI va: R "o.IncI va (Integer in Variant)", va
    l = 1: Err.Clear: o.IncL (l): R "o.IncL (l)", l
    l = 1: Err.Clear: o.IncV l: R "o.IncV l", l
    b = 255: Err.Clear: o.IncV b: R "o.IncV b (Byte 255)", b
    d = 1.5: Err.Clear: o.IncV d: R "o.IncV d", d
    va = 1: Err.Clear: o.IncV va: R "o.IncV va", va
    s = "a": Err.Clear: o.AddS s: R "o.AddS s", s
    va = "a": Err.Clear: o.AddS va: R "o.AddS va", va
    va = 5: Err.Clear: o.AddS va: R "o.AddS va (Integer 5)", va
    l = 5: Err.Clear: o.AddS l: R "o.AddS l (Long)", l
    t.Number = 5: Err.Clear: o.IncL t.Number: R "o.IncL t.Number", t.Number
    t.Number = 5: Err.Clear: o.IncL o.Number: R "o.IncL o.Number", t.Number
    ReDim a(0 To 1): Err.Clear: o.IncL a(1): R "o.IncL a(1)", a(1)
    Err.Clear: o.FillArr a: R "o.FillArr a", a(0)
    va = a: Err.Clear: o.FillArr va: R "o.FillArr va", va(0)
    Set p = t: Err.Clear: o.TakeObj p: R "o.TakeObj p", p
    Set t2 = t: Err.Clear: o.TakeObj t2: R "o.TakeObj t2 (LateThing)", t2
    Set va = t: Err.Clear: o.TakeObj va: R "o.TakeObj va", va
    Set t2 = t: Err.Clear: o.TakeThing t2: R "o.TakeThing t2", t2.Name
    Set p = t: Err.Clear: o.TakeThing p: R "o.TakeThing p", p.Name
    Set va = t: Err.Clear: o.TakeThing va: R "o.TakeThing va", va.Name
    Set c = New Collection
    Err.Clear: o.TakeThing c: R "o.TakeThing c (Collection)", TypeName(c)
    Err.Clear: o.TakeByVal t: R "o.TakeByVal t", t.Name
    Err.Clear: o.TakeByVal n: R "o.TakeByVal Nothing", t.Name
    Err.Clear: o.TakeByVal c: R "o.TakeByVal c", t.Name
    Err.Clear: o.TakeByVal 5: R "o.TakeByVal 5", t.Name

    Note "what a Variant parameter sees"
    l = 1: i = 1: b = 1: d = 1: s = "a": dt = 1: cu = 1: bo = True
    Err.Clear: X = o.Kind(l): R "Kind(l)", X
    Err.Clear: X = o.Kind(i): R "Kind(i)", X
    Err.Clear: X = o.Kind(b): R "Kind(b)", X
    Err.Clear: X = o.Kind(d): R "Kind(d)", X
    Err.Clear: X = o.Kind(s): R "Kind(s)", X
    Err.Clear: X = o.Kind(dt): R "Kind(dt)", X
    Err.Clear: X = o.Kind(cu): R "Kind(cu)", X
    Err.Clear: X = o.Kind(bo): R "Kind(bo)", X
    Err.Clear: X = o.Kind(a): R "Kind(a)", X
    Err.Clear: X = o.KindV(a): R "KindV(a)", X
    Err.Clear: X = o.Kind(t): R "Kind(t)", X
    Err.Clear: X = o.Kind(c): R "Kind(c)", X
    Err.Clear: X = o.Kind(n): R "Kind(Nothing)", X
    Err.Clear: X = o.Kind(1 + 1): R "Kind(1 + 1)", X
    Err.Clear: X = o.Kind(CVErr(5)): R "Kind(CVErr(5))", X
    CloseReport
    LateCalls2.Rest t, o, v
End Sub
