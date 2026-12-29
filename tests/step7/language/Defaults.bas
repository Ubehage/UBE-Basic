Attribute VB_Name = "Defaults"
' The Def statements and variables that are not declared: no Option Explicit here, so the compiler warns of each of them
' (vb6-lang/01-language.md; the values are VB6's, vb6-lang/measure/m129-deftypes and m130-implicit).
Option Console
Option Private Module
DefBool B
DefByte Y
DefInt A, C, X
DefLng I-L
DefLngLng G
DefLngPtr H
DefSng F
DefDbl D
DefCur M
DefDec E
DefDate W
DefStr S-T
DefVar V
Private av, bv, dv, ev, fv1, gv, hv, iv, mv, sv, vv, wv, yv, zv, sa(1 To 2), zz&
Const CC = 5, SC = 1.5
Private Type Pair
    A1 As Long
    S2 As String
End Type
Private Shown As String

Private Sub Show(ParamArray Items() As Variant)
    Dim n As Long
    For n = 0 To UBound(Items)
        Shown = Shown & " " & Items(n)
    Next
    Console.WriteLine Mid$(Shown, 2)
    Shown = ""
End Sub

Private Function aFn(b1, c1, s1, Optional z1, Optional s2)
    Show "parameters", TypeName(b1), TypeName(c1), TypeName(s1), IsMissing(z1), "[" & s2 & "]"
    aFn = 7
End Function

Private Property Get tProp()
    tProp = 12
End Property

Private Static Sub Counts()
    n = n + 1
    a = a + 2
    Show "static", n, a, TypeName(n), TypeName(a)
End Sub

Private Sub Change(x1, zq)
    zq = "set"
End Sub

Private Sub Plain()
    p = p + 1
    k% = 40000 / 2
    s = 5
    Show "plain", p, TypeName(k), k, TypeName(s), TypeName(q), VarPtr(q) <> 0
    On Error Resume Next
    n = UBound(zz2)
    Show "UBound", Err.Number
    Err.Clear
    Change 5, newone
    Show "ByRef", newone, TypeName(newone)
    For Each o In Array(1, 2): r = r + o: Next
    Show "each", r, TypeName(o)
    For i2 = 1 To 3: Next
    Show "for", i2, TypeName(i2)
    Do
        q2 = q2 + 1
        Dim z9 As Integer
        z9 = z9 + 2
    Loop Until z9 > 5 Or q2 > 10
    Show "do", q2, z9
    With New Collection
        .Add 1, "k"
        Show "with", .Count, !k
    End With
    Select Case unset
    Case 0: Show "case", "Empty is 0"
    End Select
    ReDim sr(1 To 2), nr(3)
    Show "ReDim", TypeName(sr), TypeName(nr)
    GoSub Later
    Show "GoSub", g
    Exit Sub
Later:
    g = 7
    Return
End Sub

Private Sub Jumps()
    On Error Go To Bad
    Go To First
    Show "not here"
First: Show "Go To"
    Go Sub Part
    If j = 1 GoTo 10
    Show "not here"
10  j = j + 1
    If j < 4 Go To 10 Else Show "j", j
    On j - 2 Go To First, Last
    Show "not here"
Part: j = j + 1: Return
Last: Error 5
    Show "not here"
Bad: Show "error", Err.Number
End Sub

Sub Main()
    Dim u As Pair
    Console.Show
    Show TypeName(av), TypeName(bv), TypeName(dv), TypeName(ev), TypeName(fv1), TypeName(gv), TypeName(hv), TypeName(iv)
    Show TypeName(mv), TypeName(sv), TypeName(vv), TypeName(wv), TypeName(yv), TypeName(zv), TypeName(sa), TypeName(zz)
    Show TypeName(CC), TypeName(SC), TypeName(u.A1), TypeName(u.S2)
    Show TypeName(aFn(True, 5, "t")), TypeName(tProp)
    Counts
    Counts
    Plain
    Plain
    Jumps
End Sub
