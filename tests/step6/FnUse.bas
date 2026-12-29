Attribute VB_Name = "FnUse"
Option Explicit
' The library's functions with Variants in UBE beyond what VB6 can be compared with: LongLongs, arguments that change while
' others are worked out, references handed on, missing arguments, Join of every kind of array, memory (run it with a number:
' that many rounds).
Public Gone As Long         ' the Holders that ended
Private Type Rec
    Name As String
    Any As Variant
    Fixed As String * 4
End Type
Private mPass As Long
Private mFail As Long
Private mShared As Variant
Private mText As String

Private Sub Check(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        mPass = mPass + 1
    Else
        mFail = mFail + 1
        Console.WriteLine "FAILED " & Name & ": " & Got & " instead of " & Want
    End If
End Sub

Private Function Sh(ByVal V As Variant) As String
    If IsNull(V) Then Sh = "Null" Else Sh = TypeName(V) & " " & V
End Function

Private Function E() As String
    E = "e" & Err.Number
    Err.Clear
End Function

Private Function ChangeShared(ByVal N As Long) As Long
    mShared = 12345.5
    mText = "changed"
    ChangeShared = N
End Function

Private Sub Forward(V As Variant, ByVal Want As String)
    Check "forward " & Want, Sh(Left(V, 2)) & Sh(Len(V)) & Sh(UCase(V)) & Sh(InStr(V, "b")) & Left$(V, 1), Want
End Sub

Private Function Part(V As Variant, ByVal Start As Long, Optional Length As Variant) As String
    Part = Mid$(V, Start, Length)
End Function

Private Function PartV(V As Variant, ByVal Start As Long, Optional Length As Variant) As Variant
    PartV = Mid(V, Start, Length)
End Function

Private Function Random(Optional V As Variant) As Single
    Random = Rnd(V)
End Function

Private Function Many(ParamArray P() As Variant) As String
    Many = TypeName(P) & IsArray(P) & IsMissing(P) & Join(P, "+") & VarType(P)
    If UBound(P) >= 0 Then Many = Many & TypeName(P(0)) & IsNull(P(0)) & Sh(Left(P(0), 1))
End Function

Private Sub Texts()
    Dim v As Variant, r As Rec, a(1 To 2) As Variant, s As String, n As Long, w As Variant
    mShared = "abcdef": Check "changed later", Sh(Left(mShared, ChangeShared(3))), "String abc"
    mShared = "abcdef": Check "changed later $", Left$(mShared, ChangeShared(3)), "abc"
    mShared = "abcdef": mText = "": Check "changed later typed", Mid$(mText & mShared, ChangeShared(1), 3), "abc"
    mShared = "abcdef": Check "changed in InStr", Sh(InStr(ChangeShared(1), mShared, "4")), "LongLong 4"
    mShared = "abcdef": Check "changed after", Sh(InStr(mShared, CStr(ChangeShared(1)))), "LongLong 0"
    mShared = 2.345: Check "Round", Sh(Round(mShared, ChangeShared(2))), "Double 2.35"
    s = "abc": Forward s, "String abLongLong 3String ABCLongLong 2a"
    v = "abc": Forward v, "String abLongLong 3String ABCLongLong 2a"
    n = 4567: Forward n, "String 45LongLong 4String 4567LongLong 04"
    a(2) = "xb": Forward a(2), "String xbLongLong 2String XBLongLong 2x"
    r.Any = "qb": r.Name = "rb": r.Fixed = "sb": Forward r.Any, "String qbLongLong 2String QBLongLong 2q"
    Forward r.Name, "String rbLongLong 2String RBLongLong 2r"
    Forward r.Fixed, "String sbLongLong 4String SB  LongLong 2s"
    Check "fixed", Left$(r.Fixed, 3) & "|" & Trim$(r.Fixed) & "|" & InStr(r.Fixed, "b") & "|" & r.Fixed, "sb |sb|2|sb  "
    With r
        Check "With", Left$(.Any, 1) & Left$(.Name, 1) & Sh(Left(.Any, 1)) & Left(.Name, 1), "qrString qr"
    End With
    Check "module name", Sh(Strings.Left(v, 2)) & Strings.Left$(v, 2), "String abab"
    Check "nested", Sh(UCase(Trim(Left(Mid(v & " x", 2), 3)))), "String BC"
    w = Null
    Check "nested Null", Sh(UCase(Trim(Left(Mid(w, 2), 3)))) & Sh(Len(Trim(w))) & Sh(Abs(-w)) & Sh(Str(w)) & Sh(Hex(w)), "NullNullNullNullNull"
    Check "typed parts", Left("abc", 2) & TypeName(Left("abc", 2)) & TypeName(Len("abc")) & TypeName(Abs(CInt(-1))), "abStringLongLongInteger"
    v = 9223372036854775807^
    Check "LongLong", Sh(Len(v)) & Sh(Abs(v)) & Sh(Hex(v)) & Sh(Round(v, 2)) & Sh(Int(v)) & Sgn(v), _
        "LongLong 19LongLong 9223372036854775807String 7FFFFFFFFFFFFFFFLongLong 9223372036854775807LongLong 92233720368547758071"
    v = -9223372036854775807^ - 1: Check "least LongLong", Sh(Abs(v)), "Double 9.22337203685478E+18"
    v = 4294967296#: Check "Hex of a Double", Sh(Hex(v)) & Hex$(v), "String 100000000100000000"
End Sub

Private Sub Lefts()
    Dim v As Variant, s As Single, t As Single
    v = "hello": Check "Length left out", Part(v, 2) & Part(v, 2, 3) & Sh(PartV(v, 3)) & Sh(PartV(Null, 3)) & Sh(PartV(v, 3, 1)), "elloellString lloNullString l"
    s = Random(-5): t = Rnd(0): Check "Rnd left out", CStr(Random() <> t) & CStr(Random(0) = Rnd(0)), "TrueTrue"
    s = Rnd(-1): Randomize 5: s = Rnd: v = 5: t = Rnd(-1): Randomize v: Check "Randomize", CStr(Rnd = s), "True"
    v = "5": t = Rnd(-1): Randomize v: Check "Randomize text", CStr(Rnd = s), "True"
End Sub

Private Sub Joins()
    Dim v As Variant, s(2 To 4) As String, a(1 To 3) As Variant, d() As String, n(1 To 2) As Long, r As String, g(1, 1) As String
    s(2) = "a": s(4) = "c": a(1) = 1: a(2) = "b": a(3) = 2.5
    Check "Join", Join(s) & "|" & Join(s, "") & "|" & Join(a, ", ") & "|" & Join(Delimiter:="-", SourceArray:=a), "a  c|ac|1, b, 2.5|1-b-2.5"
    v = s: Check "Join in a Variant", Join(v, "-") & Join(d) & StrPtr(Join(d)), "a--c0"
    Check "Join of calls", Join(Array("x", 1, True), "/") & Join(Split("p q")), "x/1/Truep q"
    On Error Resume Next
    r = Join(n): Check "Join of Longs", E, "e5"
    r = Join(g): Check "Join of two dimensions", E, "e5"
    v = 5: r = Join(v): Check "Join of a number", E, "e13"
    Err.Clear
    Check "params", Many() & "|" & Many(1, "b"), "Variant()TrueTrue8204|Variant()TrueFalse1+b8204IntegerFalseString 1"
End Sub

Private Function Named(ByVal Text As String, ByVal Value As Variant) As Variant
    mText = mText & Text
    If IsObject(Value) Then Set Named = Value Else Named = Value
End Function

Private Sub Choices()
    Dim h As Holder, v As Variant, n As Long, s As String, o As Holder, x As LongLong
    Set h = New Holder
    mText = "": v = IIf(Named("a", True), Named("b", 1), Named("c", 2)): Check "IIf works out everything", mText & v, "abc1"
    n = 3: Check "IIf typed", IIf(n > 2, "big", "small") & IIf(n > 5, 1, 2.5), "big2.5"
    Set o = IIf(n = 3, h, Nothing): Check "IIf object", CStr(o Is h), "True"
    Check "IIf of an array", CStr(UBound(IIf(True, Array(1, 2, 3), 0))), "2"
    Check "Choose", Choose(2, "a", n, 5) & Sh(Choose(4, 1, 2, 3)) & Choose(1.9, "x", "y"), "3Nullx"
    Check "Switch", Switch(n = 1, "one", n = 3, "three", True, "other") & Sh(Switch(n = 1, "one")), "threeNull"
    x = 5000000000^: Check "Partition", Partition(x, 0, 9000000000^, 1000000000^), "5000000000:5999999999"
    Check "Partition at the end", Partition(9223372036854775806^, 0, 9223372036854775807^, 9000000000000000000^), "9000000000000000000:9223372036854775807"
End Sub

Private Sub Errors()
    Dim v As Variant, s As String, k As Long
    On Error Resume Next
    v = "abc": s = "kept"
    s = Left(v, -1): Check "Left -1", s & E, "kepte5"
    s = Left(Array(1), 1): Check "Left of an array", s & E, "kepte13"
    s = Space(3) & Left$(CVErr(5), 1): Check "Left$ of an Error", s & E, "kepte13"
    s = Str$(Null): Check "Str$ of Null", s & E, "kepte94"
    s = Mid(v, 1, Null): Check "Mid with a Null Length", s & E, "kepte94"
    k = 7: k = Sgn(Null): Check "Sgn of Null", k & E, "7e94"
End Sub

Private Sub Round1()
    Texts
    Lefts
    Joins
    Choices
    Errors
End Sub

Sub Main(): Console.Show
    Dim n As Long, i As Long
    n = Val(Command$)
    If n < 1 Then n = 1
    For i = 1 To n: Round1: Next
    Console.WriteLine mPass & " passed, " & mFail & " failed"
End Sub
