Attribute VB_Name = "EnumMain"
Option Explicit
' Step 4: Enum (01-language.md "Enum"). Values, As EnumName, Enum.Member, Module.Enum.Member, a class's
' Public Enum, constants and bounds from members, and a long Enum of members without values. Also the
' operators of constant expressions: each constant is compared with the same expression worked out
' at run time.
' Every check prints "ok name" or "FAIL name: got [..] want [..]".

Private Fails As Long

Private Enum Local1
    [_First] = 1
    One = 1
    Two
    Three
    [_Last] = Three
End Enum

Private Enum Limits
    TopMinus = &H7FFFFFFE
    Top
    Bottom = -2147483647 - 1
    AfterBottom
    Yes = True
    AfterYes
    Twice = Top \ 2
    FromConst = ModConst * 2
    FromOther = Shade.Blue + EnumMod.Size.Large
    FromModConst = EnumMod.ModConst + 1
End Enum

Private Type HasEnum
    S As Shade
    N As Long
End Type

Const FromMember As Long = Shade.Blue + 1
Const FromQualified As Long = EnumMod.Shade.Green * 10

Private Enum Many
    M0
    M1
    M2
    M3
    M4
    M5
    M6
    M7
    M8
    M9
    M10
    M11
    M12
    M13
    M14
    M15
    M16
    M17
    M18
    M19
    M20
    M21
    M22
    M23
    M24
    M25
    M26
    M27
    M28
    M29
    M30
    M31
    M32
    M33
    M34
    M35
    M36
    M37
    M38
    M39
    M40
    M41
    M42
    M43
    M44
    M45
    M46
    M47
    M48
    M49
    M50
    M51
    M52
    M53
    M54
    M55
    M56
    M57
    M58
    M59
    M60
    M61
    M62
    M63
    M64
    M65
    M66
    M67
    M68
    M69
End Enum

Sub Main(): Console.Show
    TestValues
    TestNames
    TestTypes
    TestClass
    TestUses
    TestConstOps
    Console.WriteLine "fails " & Fails
End Sub

Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Name
    Else
        Console.WriteLine "FAIL " & Name & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub

Sub TestValues()
    Chk "first is 0", Red, "0"
    Chk "next is +1", Green, "1"
    Chk "third", Blue, "2"
    Chk "negative given", Small, "-2"
    Chk "after negative", Medium, "-1"
    Chk "given gap", Large, "10"
    Chk "after gap", Huge, "11"
    Chk "bracketed first", Local1.[_First], "1"
    Chk "same value twice", One, "1"
    Chk "after twice", Three, "3"
    Chk "bracketed from member", [_Last], "3"
    Chk "long top-1", TopMinus, "2147483646"
    Chk "long top", Top, "2147483647"
    Chk "long bottom", Bottom, "-2147483648"
    Chk "after bottom", AfterBottom, "-2147483647"
    Chk "from True", Yes, "-1"
    Chk "after True", AfterYes, "0"
    Chk "from member", Twice, "1073741823"
    Chk "from const", FromConst, "42"
    Chk "from other enums", FromOther, "12"
    Chk "from module const", FromModConst, "22"
    Chk "const from member", FromMember, "3"
    Chk "const from qualified", FromQualified, "10"
    Chk "many 0", M0, "0"
    Chk "many 51", M51, "51"
    Chk "many 69", Many.M69, "69"
    Chk "private of other module", SecretValue(), "14"
End Sub

Sub TestNames()
    Dim Red As Long
    Red = 55
    Chk "local hides member", Red, "55"
    Chk "enum.member past local", Shade.Red, "0"
    Chk "module.enum.member", EnumMod.Shade.Blue, "2"
    Chk "module.member", EnumMod.Huge, "11"
    Chk "enum hides std-lib module", Interaction.Answer, "42"
    Chk "its next", Interaction.AfterAnswer, "43"
    Chk "bare of hiding enum", AfterAnswer, "43"
    Chk "own module qualified", EnumMain.Local1.Two, "2"
End Sub

Function Next1(ByVal S As Shade) As Shade
    Next1 = S + 1
End Function

Sub Bump(ByRef S As Shade)
    S = S + 10
End Sub

Function DefaultShade(Optional ByVal S As Shade = Shade.Green) As Long
    DefaultShade = S
End Function

Sub TestTypes()
    Dim s As Shade, a(2) As Shade, d() As Size, h As HasEnum, l As Long
    Dim fixed(Shade.Blue To Huge) As Long
    s = Green
    Chk "variable", s, "1"
    Chk "len of enum variable", Len(s), "4"
    s = 123456          ' any Long, as VB6
    Chk "any long", s, "123456"
    Chk "function result", Next1(Blue), "3"
    s = Red
    Bump s
    Chk "byref", s, "10"
    Bump Shade.Red      ' a constant goes as a copy
    Chk "byref of member", Shade.Red, "0"
    Chk "optional default", DefaultShade(), "1"
    Chk "optional given", DefaultShade(Blue), "2"
    a(2) = Blue
    Chk "array", a(2), "2"
    ReDim d(1 To 2)
    d(2) = Large
    Chk "dynamic array", d(2), "10"
    h.S = Blue: h.N = 5
    Chk "udt member", h.S + h.N, "7"
    Chk "udt len", Len(h), "8"
    Chk "fixed bounds", LBound(fixed) & " " & UBound(fixed), "2 11"
    l = Large
    Chk "to long", l, "10"
    Chk "typename-free math", (Huge - Small) * 2, "26"
    Dim q As EnumMod.Shade, qa() As EnumMod.Size, hq As EnumMain.HasEnum
    q = EnumMod.Shade.Blue: ReDim qa(0): qa(0) = Huge: hq.S = Green
    Chk "qualified types", q & qa(0) & hq.S & Len(hq), "21118"
End Sub

Sub TestClass()
    Dim o As EnumCls
    Set o = New EnumCls
    o.Feeling = Angry
    Chk "class enum bare", o.Feeling, "101"
    Chk "class enum qualified", Mood.Calm, "100"
    Chk "class private enum", o.InnerSum(), "11"
End Sub

Sub TestUses()
    Dim s As Shade, t As String, i As Long
    For s = Red To Blue
        Select Case s
        Case Red: t = t & "r"
        Case Green, Shade.Blue: t = t & "gb"
        End Select
    Next
    Chk "select and for", t, "rgbgb"
    t = ""
    For i = Many.M65 To M69
        t = t & i
    Next
    Chk "for over members", t, "6566676869"
    If Shade.Blue > Green And Not (Red <> 0) Then t = "yes" Else t = "no"
    Chk "compare", t, "yes"
    Chk "concat", "c" & Blue, "c2"
End Sub

Sub TestConstOps()
    Const C1 = 17 \ 5, C2 = -17 \ 5, C3 = 17 Mod -5, C4 = -17 Mod 5, C5 = &HF0 And &H3C
    Const C6 = &HF0 Or &H0F, C7 = &HFF Xor &H0F, C8 = Not 5, C9 = Not True, C10 = 5 Eqv 3, C11 = 5 Imp 3
    Const C12 = 3 < 4, C13 = 3 >= 4, C14 = "ab" < "b", C15 = "a" = "a", C16 = -1 <> -1
    Const C17 = &H7FFFFFFFFFFFFFFF^ \ 3, C18 = (-9223372036854775807^ - 1) Mod 10, C19 = -8 And 7
    Const C20 = True And False, C21 = Not -1&, C22 = (1 = 1) Or (2 = 3)
    Dim a As LongLong, b As LongLong, x(C1 To C1 + 1) As Long
    a = 17: b = 5
    Chk "c1 \", C1, a \ b
    Chk "c2 \ negative", C2, (-a) \ b
    Chk "c3 mod", C3, a Mod (-b)
    Chk "c4 mod negative", C4, (-a) Mod b
    a = &HF0: b = &H3C
    Chk "c5 and", C5, a And b
    b = &HF
    Chk "c6 or", C6, a Or b
    a = &HFF
    Chk "c7 xor", C7, a Xor b
    a = 5: b = 3
    Chk "c8 not", C8, Not a
    Chk "c9 not true", C9, Not True
    Chk "c10 eqv", C10, a Eqv b
    Chk "c11 imp", C11, a Imp b
    Chk "c12 <", C12, (b < a - 1)
    Chk "c13 >=", C13, (b >= a - 1)
    Chk "c14 string <", C14, "ab" < "b"
    Chk "c15 string =", C15, "True"
    Chk "c16 <>", C16, "False"
    Chk "c17 64-bit \", C17, "3074457345618258602"
    Chk "c18 64-bit mod", C18, "-8"
    a = -8: b = 7
    Chk "c19 and negative", C19, a And b
    Chk "c20 boolean and", C20, "False"
    Chk "c21 not -1", C21, "0"
    Chk "c22 boolean or", C22, "True"
    Chk "bounds from \", LBound(x) & " " & UBound(x), "3 4"
End Sub
