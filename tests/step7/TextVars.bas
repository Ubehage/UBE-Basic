Attribute VB_Name = "TextVars"
' Option Compare Text with Variants, typed operands, numbers, Null and objects. VB6 and UBE compile this same file
' (vb6-lang/measure/m119-text-variants holds VB6's output).
Option Explicit
Option Compare Text

Private Sub Two(ByVal Name As String, ByVal A As Variant, ByVal B As Variant)
    Dim s As String, X As Variant
    On Error Resume Next
    X = Empty: Err.Clear: X = (A = B): s = s & " =" & P(X)
    X = Empty: Err.Clear: X = (A < B): s = s & " <" & P(X)
    X = Empty: Err.Clear: X = (A >= B): s = s & " >=" & P(X)
    X = Empty: Err.Clear: X = (A Like B): s = s & " Like" & P(X)
    X = Empty: Err.Clear: X = StrComp(A, B): s = s & " Comp" & P(X)
    X = Empty: Err.Clear: X = InStr(A, B): s = s & " In" & P(X)
    X = "no": Err.Clear
    If A = B Then X = "yes"
    s = s & " If" & P(X)
    X = "no": Err.Clear
    Select Case A
    Case B: X = "yes"
    End Select
    s = s & " Case" & P(X)
    Err.Clear
    R Name, s
End Sub

Private Function P(ByVal X As Variant) As String
    If Err.Number <> 0 Then P = "e" & Err.Number: Err.Clear: Exit Function
    If IsNull(X) Then P = "Null" Else P = CStr(X)
End Function

Public Sub Main()
    Dim t As String, V As Variant, X As Variant, n As Long, d As Double
    On Error Resume Next
    OpenReport
    Two "abc, ABC", "abc", "ABC"
    Two "abc, ABD", "abc", "ABD"
    Two "a, (empty text)", "a", ""
    Two "empty text, Empty", "", Empty
    Two "Empty, a", Empty, "a"
    Two "Null, a", Null, "a"
    Two "a, Null", "a", Null
    Two "12, text 12", 12, "12"
    Two "text 12, 12", "12", 12
    Two "1.5, 2", 1.5, 2
    Two "True, TRUE", True, "TRUE"
    Two "missing dot, x", "x", CVErr(5)
    Two "co-op, COOP", "co-op", "COOP"
    Two "e acute, E ACUTE", ChrW(233), ChrW(201)
    Two "e acute, e", ChrW(233), "e"
    Note "a typed String or number beside a Variant"
    t = "TRUE": V = True
    X = Empty: X = (t = V): R "TRUE = True", X
    t = "ABC": V = "abc"
    X = Empty: X = (t = V): R "ABC = abc", X
    X = Empty: X = (V = t): R "abc = ABC", X
    X = Empty: X = (V Like "A*"): R "abc Like A*", X
    X = Empty: X = (t Like "a*"): R "ABC Like a*", X
    V = 12: t = "12": n = 12
    X = Empty: X = (t = V): R "text 12 = Variant 12", X
    X = Empty: X = (V < "9"): R "Variant 12 < text 9", X
    X = Empty: X = (n < "9"): R "Long 12 < text 9", X
    V = "12"
    X = Empty: X = (V = n): R "Variant text 12 = Long 12", X
    V = Null
    X = Empty: X = (t = V): R "text = Null", X
    Err.Clear: X = Empty: X = (V Like t): R "Null Like text", X
    V = Empty
    X = Empty: X = (t > V): R "text 12 > Empty", X
    X = "": t = "": X = (t = V): R "empty text = Empty", X
    For n = 1 To 4
        t = Mid$("bBcC", n, 1): X = "none"
        Select Case t
        Case "B": X = "B"
        Case "A" To "D": X = "A to D"
        End Select
        R "Select Case " & t, X
    Next
    CloseReport
End Sub
