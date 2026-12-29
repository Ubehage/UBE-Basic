Attribute VB_Name = "VarRef"
Option Explicit
' Variables given ByRef to Variant parameters, ParamArray, Optional Variants and IsMissing. VB6 and UBE compile this same
' file (with Thing.cls), and their outputs are compared (vb6-lang/measure/m110-byref-variants holds VB6's).
Private mL() As Long
Private mI As Integer
Private Type Rec
    N As Integer
    S As String
    F(1 To 2) As Long
End Type

Public Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Open App.Path & "\results.txt" For Append As #1: Print #1, Text: Close #1
#End If
End Sub

Private Function E() As String
    If Err.Number <> 0 Then E = " e" & Err.Number
    Err.Clear
End Function

' What V holds, as text; it never changes Err.
Private Function Sh(ByVal V As Variant) As String
    Dim t As Thing, x As Variant, d As Double, s As String
    If VarType(V) >= 8192 Then
        s = TypeName(V) & "{"
        If Bounds(V) Then
            s = s & LBound(V) & ":" & UBound(V) & " "
            For Each x In V: s = s & Sh(x) & " ": Next
        End If
        Sh = s & "}"
    ElseIf IsObject(V) Then
        If V Is Nothing Then
            Sh = "Nothing"
        Else
            Set t = V: Sh = "<" & t.Value & ">"
        End If
    ElseIf VarType(V) = vbString Then
        Sh = "[" & V & "]"
    ElseIf VarType(V) < 2 Or VarType(V) = 10 Then
        Sh = TypeName(V)
    ElseIf VarType(V) = 11 Then
        Sh = CStr(V)
    Else
        d = V: Sh = Left$(TypeName(V), 2) & Trim$(Str$(d))
    End If
End Function

Private Function Bounds(ByVal V As Variant) As Boolean
    Dim n As Long
    On Error GoTo Done
    n = UBound(V): Bounds = True
Done:
End Function

Private Function NewThing(ByVal N As Long) As Thing
    Set NewThing = New Thing
    NewThing.Value = N
End Function

Private Sub Tell(V As Variant)
    W "  is " & TypeName(V) & VarType(V) & IsObject(V) & IsArray(V) & IsEmpty(V) & IsNumeric(V)
End Sub

' V = X, with the error it gives inside.
Private Sub Store(V As Variant, ByVal X As Variant)
    Dim s As String
    On Error Resume Next
    V = X
    s = E
    W "  store " & Sh(X) & ":" & s & " now " & Sh(V)
End Sub

Private Sub StoreSet(V As Variant, ByVal X As Variant)
    Dim s As String
    On Error Resume Next
    Set V = X
    s = E
    W "  set " & Sh(X) & ":" & s & " now " & Sh(V)
End Sub

Private Sub Types()
    Dim i As Integer, l As Long, b As Byte, o As Boolean, s As String, d As Double, f As Single, c As Currency, t As Thing, v As Variant
    On Error Resume Next
    i = 5: Tell i: Store i, 7.5: W "Integer " & i & E: Store i, 40000: W "Integer " & i & E: Store i, "x": Store i, "12": Store i, Null
    Store i, Empty: Store i, True: W "Integer " & i & E
    l = 5: Tell l: Store l, 2.5: Store l, 3000000000#: W "Long " & l & E
    b = 5: Tell b: Store b, 200: Store b, 256: Store b, -1: Store b, True: W "Byte " & b & E
    o = True: Tell o: Store o, 0: Store o, "True": Store o, 5: W "Boolean " & o & CInt(o) & E
    s = "text": Tell s: Store s, 1: Store s, Null: Store s, "": Store s, CVErr(3): W "String [" & s & "]" & E
    d = 1.5: Tell d: Store d, 2: Store d, "3": W "Double " & d & E
    f = 1.5: Tell f: Store f, 0.1: Store f, 1E+300: W "Single " & CDbl(f) & E
    c = 1.5: Tell c: Store c, 1.23456: Store c, 1E+300: W "Currency" & Sh(c) & E
    Set t = NewThing(3): Tell t: Store t, 9: W "Thing " & t.Value & E
    StoreSet t, NewThing(4): W "Thing " & t.Value & E
    StoreSet t, Nothing: W "Thing " & (t Is Nothing) & E
    Tell t: Store t, 5: W "Nothing let" & E
    v = 5: Tell v: Store v, "now text": W "Variant " & Sh(v) & E
    StoreSet v, NewThing(5): W "Variant " & Sh(v) & E
    i = 5: StoreSet i, NewThing(6): W "Integer after Set " & i & E
End Sub

Private Sub Twice(V As Variant)
    V = V * 2
End Sub

Private Sub Along(V As Variant, ByVal X As Variant)
    Store V, X
End Sub

Private Function Copy(V As Variant) As Variant
    Copy = V
    V = 0
End Function

Private Sub Places()
    Dim a(2) As Integer, r As Rec, i As Integer, t As Thing, l() As Long, v As Variant, k As Long, s As String
    On Error Resume Next
    a(1) = 21: Twice a(1): W "element " & a(1) & E
    r.N = 4: Twice r.N: W "member " & r.N & E
    r.S = "8": Twice r.S: W "String member " & r.S & E
    r.F(2) = 6: Twice r.F(2): W "element of a member " & r.F(2) & E
    mI = 9: Twice mI: W "module variable " & mI & E
    i = 3: Twice (i): W "in parentheses " & i & E
    Twice i + 0: W "expression " & i & E
    Twice 5: W "constant" & E
    Set t = NewThing(2): Twice t.Value: W "property " & t.Value & E
    i = 3: Along i, "77": W "passed along " & i & E
    i = 30000: Twice i: W "too large " & i & E
    i = 5: v = Copy(i): W "copied out " & Sh(v) & i & E
    v = Array(1, 2): Twice v(1): W "element of a Variant " & Sh(v) & E
    ReDim l(1): l(1) = 4: v = l: Twice v(1): W "element of Longs in a Variant " & Sh(v) & E
    s = "5": Twice s: W "text [" & s & "]" & E
End Sub

Private Sub Uses(V As Variant, X As Variant)
    Dim k As Long, y As Variant, i As Integer, s As String
    On Error Resume Next
    y = V: V = 1: W "  copy " & Sh(y) & Sh(V) & E
    y = V + 1: W "  sum " & Sh(y) & E
    y = V & "z": W "  text " & Sh(y) & E
    i = V: W "  Integer " & i & E
    If V = 1 Then W "  equal" & E
    If V Then W "  true" & E
    Select Case V
    Case 1: W "  one" & E
    End Select
    y = Array(V, X): V = 2: W "  Array " & Sh(y) & E
    W "  -V " & Sh(-V) & Sh(Not V) & E
    V = X: W "  V = X " & Sh(V) & Sh(X) & E
    X = "9": W "  X " & Sh(X) & Sh(V) & E
    s = V: W "  String " & s & E
    y = V = X: W "  V = X " & Sh(y) & E
    y = V < "10": W "  V < text " & Sh(y) & E
    y = CLng(V) + CDbl(V): W "  C " & Sh(y) & E
End Sub

Private Sub UsesAll()
    Dim i As Integer, l As Long, s As String, v As Variant, o As Boolean
    i = 4: l = 6: Uses i, l: W "i " & i & " l " & l
    s = "4": l = 6: Uses s, l: W "s " & s & " l " & l
    v = 4: s = "6": Uses v, s: W "v " & Sh(v) & " s " & s
    i = 4: Uses i, i: W "same " & i
End Sub

Private Sub Loops(V As Variant, ByVal First As Variant, ByVal Last As Variant)
    Dim s As String
    On Error Resume Next
    For V = First To Last: s = s & Sh(V) & " ": Next
    W "  For " & s & "after " & Sh(V) & E
End Sub

Private Sub EachIn(V As Variant, X As Variant)
    Dim s As String
    On Error Resume Next
    For Each V In X: s = s & Sh(V) & " ": Next
    W "  Each " & s & "after " & Sh(V) & E
End Sub

Private Sub LoopsAll()
    Dim i As Integer, b As Byte, d As Double, v As Variant, l() As Long, s As String
    Loops i, 1, 3: W "Integer " & i
    Loops b, 254, 255: W "Byte " & b
    Loops d, 1, 2: W "Double " & d
    Loops v, 1, 2: W "Variant " & Sh(v)
    Loops i, 1.5, 3: W "Integer from 1.5: " & i
    ReDim l(1): l(1) = 7
    EachIn v, l: W "Each " & Sh(v)
    EachIn i, l: W "Each into an Integer " & i
End Sub

Private Sub Arr(V As Variant, ByVal What As Long)
    Dim s As String, x() As Long
    On Error Resume Next
    Select Case What
    Case 1: W "  " & TypeName(V) & VarType(V) & IsArray(V) & UBound(V) & E
    Case 2: V(1) = 50: s = E: W "  store" & s
    Case 3: ReDim V(4): s = E: W "  ReDim" & s & Sh(V)
    Case 4: ReDim Preserve V(3): s = E: W "  Preserve" & s & Sh(V)
    Case 5: Erase V: s = E: W "  Erase" & s & Sh(V)
    Case 6: V = 5: s = E: W "  = 5" & s & Sh(V)
    Case 7: ReDim x(2): x(2) = 8: V = x: s = E: W "  = Longs" & s & Sh(V)
    Case 8: V = Array(1, 2): s = E: W "  = Array" & s & Sh(V)
    Case 9: ReDim V(2) As String: s = E: W "  ReDim As String" & s & Sh(V)
    Case 10: ReDim V(2) As Long: s = E: W "  ReDim As Long" & s & Sh(V)
    Case 11: Twice V(1): s = E: W "  element on" & s & Sh(V)
    Case 12: ReDim mL(9): s = E: W "  ReDim the variable" & s & Sh(V)
    End Select
End Sub

Private Sub Arrays()
    Dim l() As Long, f(1 To 2) As Long, k As Long, v As Variant, a() As Variant, n() As Long, r As Rec
    On Error Resume Next
    For k = 1 To 11
        ReDim l(1): l(0) = 3: l(1) = 4
        Arr l, k: W "l " & k & " " & Sh(l) & E
    Next
    For k = 1 To 11
        f(1) = 3: f(2) = 4
        Arr f, k: W "f " & k & " " & Sh(f) & E
    Next
    For k = 3 To 10
        v = Array(3, 4)
        Arr v, k: W "v " & k & " " & Sh(v) & E
    Next
    ReDim a(1): Arr a, 8: W "a " & Sh(a) & E
    Arr n, 1: Arr n, 3: W "none " & Sh(n) & E
    ReDim mL(1): Arr mL, 12: W "module array " & UBound(mL) & E
    r.F(1) = 1: Arr r.F, 2: W "member array " & r.F(1) & E
    ReDim mL(1): mL(1) = 5: ElemLock mL(1): W "locked element " & UBound(mL) & mL(1) & E
End Sub

Private Sub ElemLock(V As Variant)
    On Error Resume Next
    ReDim mL(5): W "  ReDim" & E
    V = 6: W "  store" & E
End Sub

Private Function Count(ParamArray P() As Variant) As String
    Dim k As Long, s As String
    s = LBound(P) & ":" & UBound(P) & " " & IsMissing(P) & IsArray(P) & VarType(P) & TypeName(P)
    For k = 0 To UBound(P)
        s = s & " " & Sh(P(k)) & IsMissing(P(k))
    Next
    Count = s
End Function

Private Sub Change(ParamArray P())
    Dim k As Long
    On Error Resume Next
    For k = 0 To UBound(P)
        P(k) = k + 100
        If Err.Number <> 0 Then W "  P(" & k & ")" & E
    Next
End Sub

Private Function After(ByVal A As Long, ParamArray P()) As String
    Dim x As Variant, s As String
    For Each x In P: s = s & Sh(x) & " ": Next
    After = A & " " & s
End Function

Private Function PassOn(ParamArray P()) As String
    PassOn = Count(P) & " / " & Count(P(0), P(1))
End Function

Private Sub OnThings(ParamArray P())
    Dim v As Variant, s As String
    On Error Resume Next
    v = P: s = E: W "  v = P " & s & Sh(v)
    v(0) = "copy": W "  own copy " & Sh(P(0)) & E
    Set P(1) = NewThing(8): s = E: W "  Set" & s & Sh(P(1))
    P(2) = P(0): s = E: W "  P(2) = P(0)" & s & Sh(P(2))
    Twice P(0): s = E: W "  on" & s & Sh(P(0))
    P(3)(1) = "in": s = E: W "  P(3)(1)" & s & Sh(P(3))
End Sub

Private Sub Params()
    Dim i As Integer, l As Long, s As String, v As Variant, t As Thing, a() As Long, d As Double, w1 As Variant
    On Error Resume Next
    W "none: " & Count() & E
    W "values: " & Count(1, "a", 2.5, Null, Empty) & E
    W "left out: " & Count(1, , 3) & E
    i = 1: l = 2: s = "3": v = 4: Set t = NewThing(5)
    W "variables: " & Count(i, l, s, v, t, Nothing) & E
    Change i, l, s, v, 5, (d), d, t.Value: W "changed: " & i & " " & l & " " & s & " " & Sh(v) & " " & d & " " & t.Value & E
    Set t = NewThing(5): Change t: W "object: " & t.Value & E
    W "after: " & After(1) & "| " & After(2, 3, "x") & E
    W "on: " & PassOn(i, "b") & E
    ReDim a(1): i = 1: v = 2: w1 = Array(1, 2)
    OnThings i, v, l, w1: W "things: " & i & " " & Sh(v) & " " & l & Sh(w1) & E
    W "array: " & Count(a) & E
    Change a(1): W "element: " & a(1) & E
End Sub

Private Function Opt(Optional ByVal A As Variant, Optional B As Variant, Optional C As Variant = 7, Optional ByVal D As Long = 3) As String
    Opt = IsMissing(A) & IsMissing(B) & IsMissing(C) & IsMissing(D) & " " & Sh(A) & Sh(B) & Sh(C) & D
End Function

Private Function Through(Optional A As Variant, Optional ByVal B As Variant) As String
    Through = Opt(A, B)
End Function

Private Sub ChangeOpt(Optional A As Variant)
    On Error Resume Next
    A = 5: W "  A = 5:" & E & Sh(A) & IsMissing(A)
End Sub

Private Sub Opts()
    Dim i As Integer, x As Variant
    On Error Resume Next
    W "none: " & Opt() & E
    W "some: " & Opt(1, , 2) & E
    W "through: " & Through() & " " & Through(1) & " " & Through(, 2) & E
    i = 3: W "typed: " & Opt(i, i, i) & E
    ChangeOpt: ChangeOpt i: W "changed " & i & E
    x = Empty: W "Empty: " & IsMissing(x) & IsMissing(5) & IsMissing(CVErr(448)) & E
End Sub

Private Sub Raises()
    Dim v As Variant, n As Integer
    On Error Resume Next
    v = 1000: Err.Raise v: W "Raise Variant: " & Err.Number & "/" & Err.Source & "/" & Err.Description: Err.Clear
    Err.Raise 1001, "src", "desc": W "Raise: " & Err.Number & "/" & Err.Source & "/" & Err.Description: Err.Clear
    v = "from": Err.Raise 1002, v, v & " here": W "Raise: " & Err.Number & "/" & Err.Source & "/" & Err.Description: Err.Clear
    Err.Raise 1003, , 55: W "Raise number text: " & Err.Number & "/" & Err.Description: Err.Clear
    n = 1004: Err.Raise n, , Empty: W "Raise Empty: " & Err.Number & "/" & Err.Description: Err.Clear
    Err.Raise 1005, , Null: W "Raise Null: " & Err.Number & "/" & Err.Description: Err.Clear
End Sub

Sub Main(): Console.Show
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1: Close #1
#End If
    W "-- types": Types
    W "-- places": Places
    W "-- uses": UsesAll
    W "-- loops": LoopsAll
    W "-- arrays": Arrays
    W "-- params": Params
    W "-- optional": Opts
    W "-- raise": Raises
End Sub
