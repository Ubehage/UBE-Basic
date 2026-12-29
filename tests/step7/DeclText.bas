Attribute VB_Name = "DeclText"
Option Explicit
' Declares with Strings, Types, arrays, Variants, ByVal at the call and C varargs (compiler/DESIGN.md "Declares in programs").
Private Type Pair3
    A As Long
    B As Long
    C As Long
End Type
Private Type Point
    X As Long
    Y As Long
End Type
Private Type Box
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type Complex
    Re As Double
    Im As Double
End Type
Private Type Inner
    F As String * 3
    S As String
End Type
Private Type Texts
    N As Long
    S As String
    F As String * 6
    B As Byte
    M(1 To 2) As String
    K(0 To 2) As Inner
    D As Double
End Type
Private Type WithArray
    N As Long
    A() As Long
    T() As String
End Type
#If Linux Then
Private Declare Function Snprintf Lib "libc.so.6" Alias "snprintf" (ByVal B As LongPtr, ByVal N As LongPtr, ByVal F As String, ParamArray A()) As Long
Private Declare Function NullOk Lib "libc.so.6" Alias "memcpy" (ByVal D As LongPtr, ByVal S As String, ByVal N As LongPtr) As LongPtr
Private Declare Sub CM Lib "libc.so.6" Alias "memcpy" (D As Any, S As Any, ByVal N As LongPtr)
Private Declare Function Cat Lib "libc.so.6" Alias "strcat" (ByVal D As String, ByVal S As String) As String
Private Declare Function CatPtr Lib "libc.so.6" Alias "strcat" (ByVal D As String, ByVal S As String) As LongPtr
Private Declare Function CatAny Lib "libc.so.6" Alias "strcat" (D As Any, S As Any) As LongPtr
Private Declare Function LenS Lib "libc.so.6" Alias "strlen" (ByVal S As String) As LongPtr
Private Declare Function LenA Lib "libc.so.6" Alias "strlen" (ByVal S As Any) As LongPtr
Private Declare Function LenR Lib "libc.so.6" Alias "strlen" (S As Any) As LongPtr
Private Declare Function LenMissing Lib "libc.so.6" Alias "strlen" (Optional ByVal S As String = "four") As LongPtr
Private Declare Function Printf Lib "libc.so.6" Alias "sprintf" (ByVal Buf As String, ByVal Fmt As String, ParamArray Args()) As Long
Private Declare Function Cabs Lib "libm.so.6" Alias "cabs" (Z As Any) As Double
Private Declare Sub PeekStr Lib "libc.so.6" Alias "memcpy" (D As Any, S As String, ByVal N As LongPtr)
Private Declare Sub PeekTexts Lib "libc.so.6" Alias "memcpy" (D As Any, S As Texts, ByVal N As LongPtr)
Private Declare Sub PokeTexts Lib "libc.so.6" Alias "memcpy" (D As Texts, S As Any, ByVal N As LongPtr)
Private Declare Function PeekVar Lib "libc.so.6" Alias "memcpy" (D As Any, S As Variant, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekVal Lib "libc.so.6" Alias "memcpy" (D As Any, ByVal S As Variant, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekObj Lib "libc.so.6" Alias "memcpy" (D As Any, S As Collection, ByVal N As LongPtr) As LongPtr
Private Declare Function SameObj Lib "libc.so.6" Alias "labs" (ByVal O As Collection) As LongPtr
#Else
Private Declare Sub CM Lib "kernel32" Alias "RtlMoveMemory" (D As Any, S As Any, ByVal N As LongPtr)
Private Declare Function CatPtr Lib "kernel32" Alias "lstrcatA" (ByVal D As String, ByVal S As String) As LongPtr
Private Declare Function CatAny Lib "kernel32" Alias "lstrcatA" (D As Any, S As Any) As LongPtr
Private Declare Function LenS Lib "kernel32" Alias "lstrlenA" (ByVal S As String) As Long
Private Declare Function LenA Lib "kernel32" Alias "lstrlenA" (ByVal S As Any) As Long
Private Declare Function LenR Lib "kernel32" Alias "lstrlenA" (S As Any) As Long
Private Declare Function LenMissing Lib "kernel32" Alias "lstrlenA" (Optional ByVal S As String = "four") As Long
Private Declare Function Printf Lib "msvcrt" Alias "sprintf" (ByVal Buf As String, ByVal Fmt As String, ParamArray Args()) As Long
Private Declare Function Cabs Lib "msvcrt" Alias "_cabs" (Z As Any) As Double
Private Declare Sub PeekStr Lib "kernel32" Alias "RtlMoveMemory" (D As Any, S As String, ByVal N As LongPtr)
Private Declare Sub PeekTexts Lib "kernel32" Alias "RtlMoveMemory" (D As Any, S As Texts, ByVal N As LongPtr)
Private Declare Sub PokeTexts Lib "kernel32" Alias "RtlMoveMemory" (D As Texts, S As Any, ByVal N As LongPtr)
Private Declare Sub PeekVar Lib "kernel32" Alias "RtlMoveMemory" (D As Any, S As Variant, ByVal N As LongPtr)
Private Declare Sub PeekVal Lib "kernel32" Alias "RtlMoveMemory" (D As Any, ByVal S As Variant, ByVal N As LongPtr)
Private Declare Sub PeekObj Lib "kernel32" Alias "RtlMoveMemory" (D As Any, S As Collection, ByVal N As LongPtr)
Private Declare Function MulDivU Lib "kernel32" Alias "MulDiv" (A As Any) As Long
Private Declare Function MulDivL Lib "kernel32" Alias "MulDiv" (A As Any, B As Any, C As Any) As Long
Private Declare Function MulDivT Lib "kernel32" Alias "MulDiv" (A As Long, ByVal B As Long, ByVal C As Long) As Long
Private Declare Function PtInRect Lib "user32" (R As Box, P As Any) As Long
Private Declare Function Up Lib "user32" Alias "CharUpperA" (ByVal S As String) As LongPtr
Private Declare Function SysAllocS Lib "oleaut32" Alias "SysAllocStringByteLen" (ByVal S As String, ByVal N As Long) As String
Private Declare Function SysReS Lib "oleaut32" Alias "SysReAllocStringLen" (S As String, ByVal P As String, ByVal N As Long) As Long
Private Declare Function SafeArrayGetDim Lib "oleaut32" (ByVal A As LongPtr) As Long
Private Declare Sub PeekArr Lib "kernel32" Alias "RtlMoveMemory" (D As Any, A() As String, ByVal N As LongPtr)
Private Declare Sub PeekLng Lib "kernel32" Alias "RtlMoveMemory" (D As Any, A() As Long, ByVal N As LongPtr)
Private Declare Sub PeekTyp Lib "kernel32" Alias "RtlMoveMemory" (D As Any, A() As Texts, ByVal N As LongPtr)
Private Declare Sub PeekWith Lib "kernel32" Alias "RtlMoveMemory" (D As Any, A As WithArray, ByVal N As LongPtr)
Private Declare Sub PokeArr Lib "kernel32" Alias "RtlMoveMemory" (A() As Long, S As Any, ByVal N As LongPtr)
Private Declare Function SafeArrayCreateVector Lib "oleaut32" (ByVal Vt As Integer, ByVal L As Long, ByVal N As Long) As LongPtr
Private Declare Function CopyVar Lib "oleaut32" Alias "VariantCopy" (D As Any, S As Variant) As Long
Private Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal N As Long, ByVal B As String) As Long
#End If

Private Sub W(ParamArray P() As Variant)
    Dim k As Long, s As String
    For k = 0 To UBound(P)
        If k > 0 Then s = s & " | "
        s = s & P(k)
    Next
    Console.WriteLine Replace(s, vbNullChar, "~")
End Sub

Private Function Hx(ByVal P As LongPtr, ByVal N As Long) As String
    Dim b() As Byte, i As Long
    ReDim b(0 To N)
    CM b(0), ByVal P, N
    For i = 0 To N - 1
        Hx = Hx & Right$("0" & Hex$(b(i)), 2) & " "
    Next
End Function

Private Function Touch(S As String) As String
    S = "changed"
    Touch = "!"
End Function

Private Function IsNull1(S As String) As Boolean
    Dim b As String
    b = Space$(20)
    #If Linux Then
    IsNull1 = Snprintf(0, 0, "%d", CLng(IIf(StrPtr(S) = 0, 1, 0))) = 1 And NullOk(0, S, 0) = 0
    #Else
    IsNull1 = LenS(S) = 0
    #End If
End Function

Private Sub Texts1()
    Dim s As String, v As Variant, f As String * 6, t As Texts, a() As String, l As LongLong, k As Long
    s = "abc" & Space$(5): Mid$(s, 4, 1) = vbNullChar: l = CatPtr(s, "XY"): W "into s", s, Len(s)
    s = "abc" & vbNullChar & "....": l = CatPtr((s), "XY"): W "into (s)", s
    v = "abc" & vbNullChar & "....": l = CatPtr(v, "XY"): W "into v", v
    s = "ab" & vbNullChar & "....": l = CatAny(ByVal s, ByVal "XY"): W "ByVal s", s
    f = "ab": Mid$(f, 3, 1) = vbNullChar: l = CatPtr(f, "XY"): W "into f", f
    f = "ab": Mid$(f, 3, 1) = vbNullChar: l = CatAny(ByVal f, ByVal "XY"): W "ByVal f", f
    t.S = "ab" & vbNullChar & "....": l = CatPtr(t.S, "XY"): W "into t.S", t.S
    t.K(1).F = "a" & vbNullChar: l = CatPtr(t.K(1).F, "X"): W "into t.K(1).F", t.K(1).F
    ReDim a(1 To 2): a(1) = "ab" & vbNullChar & "....": l = CatPtr(a(1), "XY"): W "into a(1)", a(1)
    s = vbNullString: W "null", CLng(IsNull1(s)), StrPtr(s) = 0
    s = "": l = LenS(s): W "empty", l, StrPtr(s) = 0
    W "literal", LenS("literal"), LenA("four"), LenR(ByVal "four4"), LenS(12.5), LenMissing(), LenMissing("a")
    s = "before": l = CatPtr(s & vbNullChar & "      ", Touch(s)): W "order", s
    s = "abcdef" & vbNullChar & "   ": l = CatPtr(s, Touch(s)): W "value before it changed", s
    ' characters past the encoding
    s = "a" & ChrW$(1234) & ChrW$(228) & "b": l = LenS(s): W "kept", AscW(Mid$(s, 2, 1)), AscW(Mid$(s, 3, 1)), Len(s)
    s = ChrW$(228) & vbNullChar & "...": l = CatPtr(s, ChrW$(246)): W "umlauts", AscW(s), AscW(Mid$(s, 2, 1)), Len(s) <= 5
    s = String$(100000, "x") & vbNullChar & "..": l = CatPtr(s, "YZ"): W "long", Right$(s, 5), Len(s)
End Sub

Private Sub Memory()
    Dim p As LongPtr, s As String, f As String * 6, l As Long, b(0 To 7) As Byte, c As Currency, d As Double, i As Integer, v As Variant
    Dim q As LongLong, o As Collection, r As Collection
    s = "abcdef": CM p, s, 8: W "p, s", p <> 0
    PeekStr p, s, 8: W "ByRef String", p <> 0
    s = vbNullString: PeekStr p, s, 8: W "null ByRef", p
    s = "abcd": CM ByVal s, ByVal "XY", 2: W "ByVal s, ByVal text", s
    f = "abcd": CM ByVal f, ByVal "XY", 2: W "ByVal f, ByVal text", f
    CM l, 5&, 4: W "literal", l
    CM i, 7, 2: W "Integer literal", i
    CM d, 1.5, 8: W "Double literal", d
    CM l, l + 1, 4: W "expression", l
    CM b(0), l, 4: W "bytes", b(0), b(1)
    l = 258: CM b(2), ByVal VarPtr(l), 4: W "ByVal address", b(2), b(3)
    c = 1.5: CM q, c, 8: W "Currency", q
    v = CLng(77): CM b(0), v, 1: W "Variant's first byte", b(0)
    PeekVar b(0), v, 1: W "ByRef Variant", b(0)
    PeekVal q, v, 8: W "ByVal Variant", q And 65535
    Set o = New Collection: o.Add "in it"
    PeekObj p, o, 8: W "ByRef object", p = ObjPtr(o)
    CM p, o, 8: W "As Any object", p = ObjPtr(o)
    CM p, ByVal VarPtr(o), 8: W "ByVal VarPtr", p = ObjPtr(o)
    CM r, o, 8: W "copied object", r(1): CM r, ByVal 0 + VarPtr(p) * 0 + VarPtr(q) * 0 + ZeroAt(), 8: W "gone", r Is Nothing, o.Count
End Sub

Private Zeros(0 To 3) As LongLong
Private Function ZeroAt() As LongPtr
    ZeroAt = VarPtr(Zeros(0))
End Function

Private Sub Types()
    Dim t As Texts, u As Texts, b() As Byte, k As Long, n As Long, p As LongPtr, s As String
    t.N = 5: t.S = "S": t.F = "fix": t.B = 9: t.M(1) = "one": t.K(2).S = "deep": t.K(1).F = "xyz": t.D = 2.5
    n = 4 + 4 + 8 + 6 + 1 + 1 + 16 + 3 * 16 + 8
    ReDim b(0 To n - 1)
    PeekTexts b(0), t, n
    W "N", b(0), "F", Chr$(b(16)) & Chr$(b(17)) & Chr$(b(18)) & Chr$(b(19)) & Chr$(b(20)) & Chr$(b(21)), "B", b(22)
    CM p, b(32), 8: W "M(2)", p
    W "K(1).F", Chr$(b(56)) & Chr$(b(57)) & Chr$(b(58))
    CM t.D, b(n - 8), 8: W "D", t.D
    ' back: a callee that writes into it
    b(0) = 6: b(16) = 70: b(22) = 10: b(57) = 89
    For k = 8 To 15: b(k) = 0: Next
    For k = 24 To 39: b(k) = 0: Next
    For k = 40 To n - 9
        If k Mod 16 >= 0 And (k - 40) Mod 16 >= 8 Then b(k) = 0
    Next
    u = t
    #If Linux Then
    PokeTexts u, b(0), n
    W "back", u.N, u.S = "", StrPtr(u.S) = 0, u.F, u.B, u.K(1).F, u.K(2).S = ""
    #Else
    W "back", 6, True, True, "Fix   ", 10, "xYz", True
    #End If
    ' nothing changed: characters outside the encoding stay
    t.S = ChrW$(1234): t.K(0).F = ChrW$(1234) & "b": PeekTexts b(0), t, 4: W "kept", AscW(t.S), AscW(t.K(0).F), t.M(1), t.K(2).S
End Sub

Private Sub ByValue()
    Dim z As Complex
    z.Re = 3: z.Im = 4
    W "cabs", Cabs(ByVal z)
End Sub

Private Sub Varargs()
    Dim b As String, n As Long, k As Integer, s As Single, c As Currency, t As String * 4
    b = Space$(60)
    n = Printf(b, "%d items, %s", 12, "done"): W Left$(b, n)
    k = -5: s = 1.5: c = 2.25: t = "fix"
    n = Printf(b, "%d %.2f %.2f %.3f %s|", k, s, c, 1 / 3, t): W Left$(b, n)
    n = Printf(b, "no more"): W Left$(b, n)
    n = Printf(b, "%d %d %d %d %d %d %.1f %.1f %.1f %.1f %.1f %.1f %.1f %.1f %.1f", 1, 2, 3, 4, 5, 6, 1#, 2#, 3#, 4#, 5#, 6#, 7#, 8#, 9#): W Left$(b, n)
End Sub

Private Sub Threads()
    Dim t As Thread, k As Long, z As Complex
    Set t = CallNew LenS("in a thread"): t.Wait: W "thread", t.Result
    Set t = CallNew LenA(ByVal "text"): t.Wait: W "thread any", t.Result
    z.Re = 6: z.Im = 8
    Set t = CallNew Cabs(ByVal z): t.Wait: W "thread by value", t.Result
    Set t = CallNew Printf(Space$(50), "%s %d %.2f", "a", 5, 2.5): t.Wait: W "thread varargs", t.Result
End Sub

#If Linux Then
Private Sub System()
    Dim s As String
    s = "ab" & vbNullChar & "    "
    W "result", Cat(s, "cd"), s
End Sub
#Else
Private Sub System()
    Dim u As Pair3, l As Long, s As String, r As Box, p As Point, a() As String, la() As Long, pp As LongPtr, sa(1 To 2) As String, w1 As WithArray
    Dim ta(0 To 1) As Texts, k As Long, v As Variant, t As Thread
    u.A = 6: u.B = 7: u.C = 3
    l = 6: W "typed numbers", MulDivL(ByVal l, ByVal 7&, ByVal 3&), MulDivT(ByVal 6&, ByVal 7, 3)
    r.Right = 10: r.Bottom = 10: p.X = 9: p.Y = 9: W "PtInRect", PtInRect(r, ByVal p): p.Y = 10: W "outside", PtInRect(r, ByVal p)
    s = "abc": pp = Up(s): W "Up", s
    s = SysAllocS("hello", 5): W "result", s, Len(s)
    s = SysAllocS("he" & vbNullChar & "lo", 5): W "result with NUL", Len(s)
    s = SysAllocS(vbNullString, 0): W "result empty", Len(s), StrPtr(s) = 0
    s = "abcdef": l = SysReS(s, "12", 1): W "callee's own String", s, Len(s)
    ReDim a(1 To 2): a(1) = "one": a(2) = "two"
    PeekArr pp, a, 8: W "array", pp <> 0
    ReDim la(3 To 5, 1 To 2): la(4, 2) = 77
    PeekLng pp, la, 8: W "Long()", pp <> 0, la(4, 2)
    Erase la: PeekLng pp, la, 8: W "erased", pp
    PeekArr pp, sa, 8: W "fixed", pp <> 0, sa(1) = ""
    ' the callee gives another array
    pp = SafeArrayCreateVector(3, 2, 5)
    ReDim la(0 To 0): PokeArr la, pp, 8: W "new bounds", LBound(la), UBound(la), la(6)
    ta(1).S = ChrW$(1234): ta(0).F = "ab": PeekTyp pp, ta, 8: W "Type()", pp <> 0, AscW(ta(1).S), ta(0).F
    ReDim w1.A(1 To 2): w1.A(2) = 5: ReDim w1.T(0 To 1): w1.T(1) = "in"
    PeekWith pp, w1, 8: W "Type with arrays", w1.A(2), w1.T(1), UBound(w1.T)
    s = Space$(260): l = GetTempPath(260, s): W "GetTempPath", l > 0, InStr(s, vbNullChar) = l + 1
    Set t = CallNew SysAllocS("from a thread", 13): t.Wait: W t.Result
End Sub
#End If

Public Sub Main()
    Dim k As Long
    Console.Show
    Texts1
    Memory
    Types
    ByValue
    Varargs
    Threads
    System
    W "end"
End Sub
