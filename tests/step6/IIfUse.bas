Attribute VB_Name = "IIfUse"
Option Console
Option Explicit
' IIf between numbers, which the compiler makes without a call: values, types, errors, order. Expected: 97 good, 0 wrong.
Private good As Long, bad As Long, calls As Long, g As Long
Private Type Rec
    N As Integer
    A(0 To 2) As Long
End Type
Private Sub Same(ByVal Name As String, ByVal A As String, ByVal B As String)
    If A = B Then good = good + 1 Else bad = bad + 1: Console.WriteLine Name & ": " & A & " instead of " & B
End Sub
Private Function Bump() As Long
    calls = calls + 1: g = g + 10: Bump = g
End Function
Private Function Takes(ByVal V As Long) As String
    Takes = "L" & V
End Function
Private Function TakesI(ByVal V As Integer) As String
    TakesI = "I" & V
End Function
Private Function TakesV(ByVal V As Variant) As String
    TakesV = TypeName(V) & V
End Function
Private Function TakesR(V As Variant) As String
    TakesR = TypeName(V) & V
End Function
Private Sub Fails(ByVal Which As Long, ByVal Want As Long)
    Dim i As Integer, b As Byte, l As Long, d As Double
    On Error Resume Next
    l = 70000: d = 1E+20
    Select Case Which
    Case 1: i = IIf(l > 1, l, 1)
    Case 2: b = IIf(l > 1, -1, 1)
    Case 3: l = IIf(l > 1, d, 1#)
    Case 4: i = IIf(l > 1, 1, l)
    Case 5: l = IIf(l > 1, 1, l \ (l - l))
    End Select
    Same "error " & Which, Err.Number, Want
End Sub
Sub Main()
    Dim i As Integer, l As Long, q As LongLong, d As Double, s As Single, b As Byte, t As Boolean, v As Variant, k As Long, r As Rec, x As String
    Dim o As Object, c As Currency, dt As Date
    Console.Show
    For k = 0 To 1
        i = 30000: l = -5: q = 5000000000^: d = 2.5: s = 1.5: b = 200
        Same "type1", TypeName(IIf(k = 1, 1, 2)) & IIf(k = 1, 1, 2), "Integer" & (2 - k)
        Same "type2", TypeName(IIf(k, l, i)) & IIf(k, l, i), IIf(k, "Long-5", "Integer30000")
        Same "type3", TypeName(IIf(k, s, d)) & IIf(k, s * 2, d), IIf(k, "Single3", "Double2" & Mid$(CStr(1.5), 2, 1) & "5")
        Same "type4", TypeName(IIf(k, b, True)), IIf(k, "Byte", "Boolean")
        Same "type5", TypeName(IIf(k, q, b)) & IIf(k, q, b), IIf(k, "LongLong5000000000", "Byte200")
        l = IIf(k, b, -7): Same "l1", l, IIf(k, "200", "-7")
        l = IIf(k, True, 7): Same "l2", l, IIf(k, "-1", "7")
        l = IIf(k, 2.5, 3.5): Same "l3", l, IIf(k, "2", "4")
        l = IIf(k, 1, 3.5): Same "l4", l, IIf(k, "1", "4")
        d = IIf(k, 2.25, 3): Same "d1", CStr(d * 4), IIf(k, "9", "12")
        d = IIf(k, l, i): Same "d2", CStr(d), IIf(k, "1", "30000")
        t = IIf(k, 5, 0): Same "t1", CStr(CLng(t)), CStr(-k)
        t = IIf(k > 0, l < 0, l > 0): Same "t2", CStr(CLng(t)), IIf(k, "0", "-1")
        q = IIf(k, -b, 5): Same "q", CStr(q), IIf(k, "-200", "5")
        x = IIf(k, 1, 22): Same "s1", x, IIf(k, "1", "22")
        c = IIf(k, 1, 22): Same "c1", CStr(c), IIf(k, "1", "22")
        v = IIf(k, 1, 22): Same "v1", TypeName(v) & v, IIf(k, "Integer1", "Integer22")
        v = IIf(k, i, i) + 10000: Same "grow", TypeName(v) & v, "Long40000"
        Same "param", Takes(IIf(k, 3, l)) & TakesI(IIf(k, 4, 5)) & TakesV(IIf(k, 6, 7)) & TakesR(IIf(k, 8, 9)), IIf(k, "L3I4Integer6Integer8", "L4I5Integer7Integer9")
        Same "nested", Takes(IIf(k, IIf(k = 1, 5, 6), 7)), IIf(k, "L5", "L7")
        Same "nested2", Takes(IIf(IIf(k, True, False), 1, 2)), IIf(k, "L1", "L2")
        ' both are worked out, and a variable is looked at last
        g = 1: calls = 0
        l = IIf(k, g, Bump()): Same "order", l & "/" & calls, "11/1"
        g = 1: r.N = 3: r.A(1) = 4
        l = IIf(k, r.N, r.A(1)): Same "udt", CStr(l), IIf(k, "3", "4")
        l = IIf(TruePart:=1, FalsePart:=2, Expression:=k): Same "named", CStr(l), IIf(k, "1", "2")
        If IIf(k, 1, 0) Then x = "yes" Else x = "no"
        Same "if", x, IIf(k, "yes", "no")
        If IIf(k, 1, 0) = 1 Then x = "yes" Else x = "no"
        Same "compare", x, IIf(k, "yes", "no")
        Same "abs", TypeName(IIf(k, Abs(l), Int(2.5))), IIf(k, "Long", "Double")
        l = 1: b = 1: i = 4
        Same "or1", TypeName(IIf(k, 2, 4) Or 1) & (IIf(k, 2, 4) Or 1), IIf(k, "Integer3", "Integer5")
        Same "or2", TypeName(IIf(k, 2, 40000) Or l) & (IIf(k, 2, 40000) Or l), IIf(k, "Long3", "Long40001")
        Same "or3", TypeName(IIf(k, 2, 40000) Or i) & (IIf(k, 2, 40000) Or i), IIf(k, "Integer6", "Long40004")
        Same "or4", TypeName(b Or IIf(k, 2, 4)) & (b Or IIf(k, 2, 4)), IIf(k, "Integer3", "Integer5")
        Same "or5", TypeName(IIf(k, 2, 4) Or IIf(k, 8, 16)) & (IIf(k, 2, 4) Or IIf(k, 8, 16)), IIf(k, "Integer10", "Integer20")
        Same "or6", TypeName(IIf(k, 2, q) Or IIf(k, l, 16)) & (IIf(k, 2, 4) Or IIf(k, l, 16)), IIf(k, "Long3", "LongLong20")
        Same "or7", TypeName(IIf(k, True, False) Or (l = 5)), "Boolean"
        Same "and", TypeName(l And IIf(k, q, 1)), IIf(k, "LongLong", "Long")
        Same "xor", TypeName(b Xor IIf(k, b, b)) & (b Xor IIf(k, b, b)), "Byte0"
        Same "cmp1", TypeName(IIf(k, 2, 40000) > 100) & CLng(IIf(k, 2, 40000) > 100) & CLng(100 < IIf(k, 2, 40000)), IIf(k, "Boolean00", "Boolean-1-1")
        Same "cmp2", CStr(CLng(IIf(k, True, 5) = -1)), CStr(-k)
        Same "sum1", TypeName(IIf(k, 2, 4) + d) & (IIf(k, 2, 4) + d) * 4, IIf(k, "Double12", "Double120016")
        Same "sum2", TypeName(IIf(k, 2, 4) * s), "Single"
        Same "sum3", TypeName(IIf(k, 2, 4) - l) & (IIf(k, 2, 4) - l), IIf(k, "Long1", "Long3")
        Same "sum4", TypeName(IIf(k, 30000, 20000) + 20000) & (IIf(k, 30000, 20000) + 20000), IIf(k, "Long50000", "Long40000")
        l = IIf(k, 1, 2)
        dt = #1/2/2020#
        Same "date", TypeName(IIf(k, Int(dt), dt)), "Date"
        Same "text", IIf(k, "a", 5), IIf(k, "a", "5")
        Same "obj", TypeName(IIf(k, Nothing, 5)), IIf(k, "Nothing", "Integer")
        For l = 1 To IIf(k, 3, 2): Next
        Same "loop", CStr(l), IIf(k, "4", "3")
    Next
    Fails 1, 6: Fails 2, 6: Fails 3, 6: Fails 4, 0: Fails 5, 11
    Console.WriteLine good & " good, " & bad & " wrong"
End Sub
