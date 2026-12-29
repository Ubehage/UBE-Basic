Attribute VB_Name = "FixStrMain"
Option Explicit
' Step 4: fixed-length strings, String * n (compiler/DESIGN.md "Fixed-length strings"). The expected
' values are VB6's (vb6-lang/measure/m87-fixstr/results.txt); U+0000 is shown as ~.

Private Const N3 As Long = 3

Private Type FRec
    F As String * 4
    L As Long
End Type

Private Type Pair
    Names(1 To 2) As String * 2
    Rec As FRec
End Type

Private Fails As Long
Private Mod4 As String * 4
Private ModArr(1 To 2) As String * 2
Private Seen As String

Sub Main(): Console.Show
    Dim f As String * 4, g As String * N3, u As FRec, dyn() As String * 2, fa(1 To 2) As String * 3
    Dim h As String * 4, v As String, u2 As FRec, p(1 To 2) As Pair, k As Long, big As String * 70000
    Const W = 2 + 3
    Dim w5 As String * W
    ' start
    Chk "new String*4", Vis(f), "~~~~"
    Chk "Len(new String*4)", CStr(Len(f)), "4"
    Chk "LenB(new String*4)", CStr(LenB(f)), "8"
    Chk "module String*4", Vis(Mod4), "~~~~"
    Chk "module array element", Vis(ModArr(1)), "~~"
    Chk "UDT member", Vis(u.F), "~~~~"
    Chk "Len(FRec)", CStr(Len(u)), "8"
    Chk "LenB(FRec)", CStr(LenB(u)), "12"
    Chk "local Const length", CStr(Len(w5)), "5"
    Chk "70000 long", CStr(Len(big)), "70000"
    ' assign
    f = "ab": Chk "f = ""ab""", Vis(f), "ab  "
    f = "abcdef": Chk "f = ""abcdef""", Vis(f), "abcd"
    f = "": Chk "f = """"", Vis(f), "    "
    f = vbNullString: Chk "f = vbNullString", Vis(f), "    "
    f = 12: Chk "f = 12", Vis(f), "12  "
    Chk "CLng(f)", CStr(CLng(f) + 1), "13"
    g = "abcd": Chk "String * N3 = ""abcd""", Vis(g), "abc"
    f = "ab": Chk "(f = ""ab"")", CStr(f = "ab"), "False"
    Chk "(f = ""ab  "")", CStr(f = "ab  "), "True"
    Chk "f & ""|""", f & "|", "ab  |"
    Chk "Trim$(f)", Trim$(f) & "|", "ab|"
    Chk "InStr(f, ""b"")", CStr(InStr(f, "b")), "2"
    Chk "f Like ""ab*""", CStr(f Like "ab*"), "True"
    Select Case f
    Case "ab": Chk "Select Case f", "ab", "ab  "
    Case "ab  ": Chk "Select Case f", "ab  ", "ab  "
    Case Else: Chk "Select Case f", "else", "ab  "
    End Select
    ' passing
    f = "ab"
    SetIt f
    Chk "inside SetIt f", Seen, "ab  "
    Chk "after SetIt f (ByRef String param)", Vis(f), "long"
    f = "ab"
    SetVal f
    Chk "after SetVal f (ByVal)", Vis(f), "ab  "
    u.F = "cd"
    SetIt u.F
    Chk "inside SetIt u.F", Seen, "cd  "
    Chk "after SetIt u.F", Vis(u.F), "long"
    fa(1) = "qq"
    SetIt fa(1)
    Chk "inside SetIt fa(1)", Seen, "qq "
    Chk "after SetIt fa(1)", Vis(fa(1)), "lon"
    Chk "Twice f, f", Twice(f, f), "AB"
    Chk "after Twice f, f", Vis(f), "B   "
    f = "ab"
    On Error Resume Next
    SetFail f
    Chk "SetFail f: error", CStr(Err.Number), "5"
    On Error GoTo 0
    Chk "after SetFail f (no write-back)", Vis(f), "ab  "
    ' arrays
    fa(2) = "wxyz": Chk "fa(2) = ""wxyz""", Vis(fa(2)), "wxy"
    ReDim dyn(1 To 2)
    Chk "ReDim dyn(1)", Vis(dyn(1)), "~~"
    dyn(2) = "k": ReDim Preserve dyn(1 To 3)
    Chk "ReDim Preserve dyn(2) & dyn(3)", Vis(dyn(2) & dyn(3)), "k ~~"
    Erase fa
    Chk "Erase fixed array: fa(2)", Vis(fa(2)), "~~~"
    Erase dyn
    On Error Resume Next
    k = UBound(dyn)
    Chk "Erase dyn: UBound", CStr(Err.Number), "9"
    On Error GoTo 0
    ' statements
    f = "abcd": Mid(f, 2, 2) = "XYZ": Chk "Mid(f, 2, 2) = ""XYZ""", Vis(f), "aXYd"
    f = "abcd": Mid(f, 3) = "XYZ": Chk "Mid(f, 3) = ""XYZ""", Vis(f), "abXY"
    f = "abcd": LSet f = "Q": Chk "LSet f = ""Q""", Vis(f), "Q   "
    f = "abcd": RSet f = "Q": Chk "RSet f = ""Q""", Vis(f), "   Q"
    f = "abcd": RSet f = "longer": Chk "RSet f = ""longer""", Vis(f), "long"
    Chk "Static String*3: Bump & Bump", Vis(Bump() & Bump()), "~~~~~~"
    h = f: Chk "fixed = fixed", Vis(h), "long"
    v = h: Chk "Len(var = fixed)", CStr(Len(v)), "4"
    ' Types holding String * n
    u.F = "one": u.L = 7
    u2 = u
    u2.F = "two"
    Chk "UDT copy", Vis(u.F) & Vis(u2.F) & u2.L, "one two 7"
    Chk "Function gives a Type", Vis(MakeRec("xyz12").F), "xyz1"
    p(2).Names(1) = "abc": p(2).Rec.F = "r"
    Chk "nested members", Vis(p(2).Names(1)) & "|" & Vis(p(2).Names(2)) & "|" & Vis(p(2).Rec.F), "ab|~~|r   "
    With p(1)
        .Names(2) = "w"
        .Rec.F = "with"
    End With
    Chk "With", Vis(p(1).Names(2)) & Vis(p(1).Rec.F), "w with"
    ' a class and another module
    Dim a As New Holder, b As New Holder
    a.Name = "Abcdefg": b.Name = "b"
    Chk "class field", Vis(a.Name) & "|" & Vis(b.Name), "Abcde|b    "
    Chk "class Static", a.Count() & a.Count() & a.Count() & "|" & b.Count(), "+  ++ +++|+  "
    FixLib.Code = "zz"
    Chk "Module.Name", Vis(FixLib.Code) & FixLib.Tag(), "zz [zz ]"
    Code = "1234"
    Chk "module variable", FixLib.Tag(), "[123]"
    Console.WriteLine "fails " & Fails
End Sub

Sub SetIt(S As String)
    Seen = Vis(S)
    S = "longer text"
End Sub

Sub SetVal(ByVal S As String)
    S = "zz"
End Sub

' Two ByRef copies of one String * n: each is written back after the call, in order.
Function Twice(A As String, B As String) As String
    A = "A": B = "B"
    Twice = A & B
End Function

' A ByRef String changed, then an error.
Sub SetFail(S As String)
    S = "fail"
    Err.Raise 5
End Sub

Function Bump() As String
    Static St As String * 3
    St = St & "x"
    Bump = St
End Function

Function MakeRec(ByVal S As String) As FRec
    MakeRec.F = S
End Function

' U+0000 shown as ~.
Function Vis(ByVal S As String) As String
    Vis = Replace(S, ChrW(0), "~")
End Function

Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Name
    Else
        Console.WriteLine "FAIL " & Name & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub
