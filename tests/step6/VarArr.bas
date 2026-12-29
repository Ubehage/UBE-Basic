Attribute VB_Name = "VarArr"
Option Explicit
' Arrays in Variants: Array, v(i), ReDim, Erase, For Each, arrays from and to typed arrays, Byte arrays and text. VB6 and
' UBE compile this same file (with Thing.cls and VarArrB.bas), and their outputs are compared
' (vb6-lang/measure/m109-variant-arrays holds VB6's).
Private mV As Variant
Private mA() As Long
Private mCalls As Long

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

Private Function Dims(ByVal V As Variant) As Long
    Dim k As Long, n As Long
    On Error GoTo Done
    For k = 1 To 60
        n = UBound(V, k)
        Dims = k
    Next
Done:
End Function

' The value V as text: its type, and of an array its bounds and elements.
Public Function Show(ByVal V As Variant) As String
    Dim s As String, k As Long, n As Long, x As Variant, d As Double, t As Thing
    If IsArray(V) Then
        s = TypeName(V) & VarType(V) & "("
        n = Dims(V)
        For k = 1 To n
            s = s & IIfS(k > 1, ",", "") & LBound(V, k) & ":" & UBound(V, k)
        Next
        s = s & ")"
        If n > 0 Then
            s = s & "{"
            For Each x In V
                s = s & Show(x) & " "
            Next
            s = s & "}"
        End If
        Show = s
    ElseIf IsObject(V) Then
        If V Is Nothing Then
            Show = "Nothing"
        Else
            Set t = V: Show = "<" & t.Value & ">"
        End If
    ElseIf VarType(V) = vbString Then
        Show = "[" & V & "]"
    ElseIf VarType(V) < 2 Then
        Show = TypeName(V)
    ElseIf VarType(V) = 11 Then
        Show = CStr(V)
    ElseIf VarType(V) = 10 Then
        Show = "Err"
    Else
        d = V: Show = Left$(TypeName(V), 2) & Trim$(Str$(d))
    End If
End Function

Private Function IIfS(ByVal C As Boolean, ByVal A As String, ByVal B As String) As String
    If C Then IIfS = A Else IIfS = B
End Function

Private Function NewThing(ByVal N As Long) As Thing
    Set NewThing = New Thing
    NewThing.Value = N
End Function

Private Function Longs() As Long()
    Dim a() As Long
    ReDim a(1 To 3)
    a(1) = 10: a(2) = 20: a(3) = 30
    Longs = a
End Function

Private Function Made() As Variant
    mCalls = mCalls + 1
    Made = Array(1, "two", Array(3, 4))
End Function

Private Sub Making()
    Dim v As Variant, w1 As Variant, t As Thing, d As Double
    W "Array: " & Show(Array(1, "a", 2.5, True, Null, Empty, CByte(3), 70000, 1@, 2!))
    W "Array(): " & Show(Array())
    W "nested: " & Show(Array(1, Array("x", Array()), 2))
    Set t = NewThing(7)
    v = Array(t, Nothing, t.Value)
    W "objects: " & Show(v) & IsObject(v(0)) & IsObject(v(1)) & (v(0) Is t) & (v(1) Is Nothing)
    v = Array(1, 2): w1 = v: w1(0) = 9
    W "copies: " & Show(v) & Show(w1)
    v = Made()
    W "function: " & Show(v) & Show(Made()(1)) & Show(Made()(2)(1)) & mCalls
    v = Longs()
    W "typed function: " & Show(v) & Longs()(2)
    v = Split("a,b,c", ",")
    W "split: " & Show(v)
    W "tests: " & IsArray(v) & IsArray(5) & IsEmpty(v) & IsNull(v) & IsNumeric(v) & IsObject(v) & IsError(v) & VarType(v)
End Sub

Private Sub Typed()
    Dim b() As Byte, i() As Integer, l() As Long, s() As String, d() As Double, f() As Single, c() As Currency
    Dim o() As Boolean, v() As Variant, t() As Thing, z() As Long, fx(1 To 2, 0 To 1) As Integer
    Dim a As Variant, k As Long
#If UBE Then
    Dim x() As Thing
#Else
    Dim x() As Object
#End If
    ReDim b(1): ReDim i(1): ReDim l(1): ReDim s(1): ReDim d(1): ReDim f(1): ReDim c(1): ReDim o(1): ReDim v(1): ReDim t(1): ReDim x(1)
    b(1) = 200: i(1) = -5: l(1) = 70000: s(1) = "txt": d(1) = 1.5: f(1) = 0.25: c(1) = 1.2345: o(1) = True: v(1) = "v"
    Set t(1) = NewThing(1): Set x(1) = NewThing(2)
    fx(1, 0) = 1: fx(2, 0) = 2: fx(1, 1) = 3: fx(2, 1) = 4
    a = b: W Show(a): a = i: W Show(a): a = l: W Show(a): a = s: W Show(a): a = d: W Show(a): a = f: W Show(a)
    a = c: W Show(a): a = o: W Show(a): a = v: W Show(a): a = t: W Show(a): a = x: W Show(a): a = fx: W Show(a)
    W "2 dims: " & a(2, 1) & a(1, 1) & UBound(a, 2)
    a = l: a(0) = 5: l(1) = 6
    W "own copy: " & Show(a) & Show(l)
    ' an array without elements
    a = z
    W "none: " & TypeName(a) & VarType(a) & IsArray(a) & Dims(a)
    On Error Resume Next
    k = a(0): W "none (0):" & E
    k = UBound(a): W "none UBound:" & E
    z = a: W "none back:" & E
    For Each a In z: W "?": Next
    W "none each:" & E
End Sub

Private Sub Back()
    Dim l() As Long, i() As Integer, s() As String, v() As Variant, t() As Thing, a As Variant
#If UBE Then
    Dim x() As Thing
#Else
    Dim x() As Object
#End If
    On Error Resume Next
    ReDim l(1): l(0) = 1
    a = Longs(): l = a: W "Long() = Long(): " & Show(l) & E
    a(1) = 99: W "own: " & l(1)
    i = a: W "Integer() = Long():" & E
    v = a: W "Variant() = Long():" & E
    a = Array(1, 2): v = a: W "Variant() = Array: " & Show(v) & E
    l = a: W "Long() = Array:" & E & Show(l)
    l = Array(1, 2): W "Long() = Array( ):" & E
    a = 5: l = a: W "Long() = 5:" & E & Show(l)
    a = Empty: l = a: W "Long() = Empty:" & E
    a = "x": s = a: W "String() = text:" & E
    a = Null: l = a: W "Long() = Null:" & E
    s = Split("p q"): a = s: s = a: W "String(): " & Show(s) & E
    ReDim t(1): Set t(0) = NewThing(3): a = t: x = a: W "Object() = Thing():" & E
    t = a: W "Thing() = Thing():" & E & Show(t)
    ReDim x(1): Set x(0) = NewThing(4): a = x: t = a: W "Thing() = Object():" & E
End Sub

Private Sub Indexing()
    Dim v As Variant, r As Variant, a(1 To 2, 1 To 3) As Long, k As Long, n As Long
    On Error Resume Next
    v = Array(10, 11, 12, 13, 14)
    W "round: " & v(1.5) & v(2.5) & v("3") & v(True + 1) & v(0.4) & E
    r = v(5): W "above:" & E
    r = v(-1): W "below:" & E
    r = v(0, 0): W "two:" & E
    r = v("x"): W "text:" & E
    r = v(Null): W "Null:" & E
    r = v(Empty): W "Empty: " & r & E
    a(2, 3) = 5: v = a
    r = v(2, 3): W "2 dims: " & r & E
    r = v(2): W "one of 2:" & E
    r = v(3, 1): W "outside:" & E
    v = Empty: r = v(0): W "of Empty:" & E
    v = 5: r = v(0): W "of 5:" & E
    v = "abc": r = v(0): W "of text:" & E
    v = Null: r = v(0): W "of Null:" & E
    v = CVErr(3): r = v(0): W "of Error:" & E
    v = Empty: v(0) = 1: W "store in Empty:" & E
    v = 5: v(0) = 1: W "store in 5:" & E
    v = "abc": v(1) = "z": W "store in text:" & E
    v = Empty: n = UBound(v): W "UBound Empty:" & E
    v = 5: n = LBound(v): W "LBound 5:" & E
    v = Array(1): n = UBound(v, 2): W "UBound 2:" & E
    n = UBound(v, 0): W "UBound 0:" & E
    v = Array(3, 1, 2)
    W "index of index: " & v(v(1)) & v(v(v(1))) & E
    k = 1: v(k) = v(k) + v(0): W "sum: " & Show(v) & E
End Sub

Private Sub Storing()
    Dim v As Variant, i(2) As Integer, b(2) As Byte, o(2) As Boolean, s(2) As String, d(2) As Double, c(1) As Currency
    Dim t As Thing, f(1) As Single, five As Variant
#If UBE Then
    Dim x(2) As Thing
#Else
    Dim x(2) As Object
#End If
    On Error Resume Next
    Set t = NewThing(8)
    v = i
    v(0) = "12": v(1) = 2.5: v(2) = True: W "Integer: " & Show(v) & E
    v(0) = 40000: W "too large:" & E & Show(v)
    v(0) = "x": W "text:" & E
    v(0) = Null: W "Null:" & E
    v(0) = Empty: W "Empty: " & Show(v) & E
    v(0) = t: W "object: " & Show(v) & E
    v(0) = Array(1): W "array:" & E
    v(0) = CVErr(5): W "Error:" & E
    v = b: v(0) = 255: v(1) = 256: W "Byte: " & Show(v) & E
    v = o: v(0) = 5: v(1) = "True": v(2) = "0": W "Boolean: " & Show(v) & CInt(v(0)) & E
    v = s: v(0) = 1.5: v(1) = True: v(2) = "abc": W "String: " & Show(v) & E
    v(0) = Null: W "String Null:" & E
    v = d: v(0) = "2.5": v(1) = 7: W "Double: " & Show(v(1)) & E
    v = c: v(0) = 1.23456: W "Currency: " & Show(v) & E
    v = f: v(0) = 0.5: v(1) = 1E+300: W "Single: " & Show(v) & E
    v = x: Set v(0) = t: W "Set Object: " & Show(v) & E
    v(1) = 5: W "Let Object:" & E
    five = 5
    Set v(1) = five: W "Set 5:" & E
    v = Array(1, 2, 3)
    Set v(0) = t: v(1) = t: W "Variant: " & Show(v) & IsObject(v(0)) & IsObject(v(1)) & E
    v(2) = Array(7, 8): v(2)(1) = 80: W "nested: " & Show(v) & v(2)(1) & E
    v(2)(5) = 1: W "nested outside:" & E
    Set v = v(0): W "itself: " & Show(v) & E
    v = i: Set v(0) = t: W "Set Integer:" & E
    v = Array(1, 2): v(0) = v: W "in itself: " & Show(v) & E
    v = v(0): W "out of itself: " & Show(v) & E
    v = v: W "v = v: " & Show(v) & E
End Sub

Private Sub Fields()
    Dim t As Thing, a(2) As Variant, r As Variant
    On Error Resume Next
    a(0) = Array(1, 2, 3): a(0)(1) = "in": W "element: " & Show(a) & a(0)(1) & E
    Set t = NewThing(1)
    t.Kept = Array(4, 5): r = t.Kept: W "field: " & Show(r) & t.Kept(1) & E
    ' (t.Kept(1) = 50 changes only a copy in VB6; UBE refuses it)
    W "field store: " & Show(t.Kept) & E
End Sub

Private Sub Redims()
    Dim v As Variant, i(1) As Integer, k As Long
    On Error Resume Next
    ReDim v(2): W "of Empty: " & Show(v) & E
    v(1) = 5: ReDim Preserve v(3): W "Preserve: " & Show(v) & E
    ReDim v(1 To 2) As Integer: W "As Integer: " & Show(v) & E
    v(1) = 7
    ReDim Preserve v(1 To 3) As Integer: W "Preserve As Integer: " & Show(v) & E
    ReDim Preserve v(1 To 4): W "Preserve without As: " & Show(v) & E
    ReDim Preserve v(1 To 4) As Long: W "Preserve As Long: " & Show(v) & E
    ReDim v(1): W "without As: " & Show(v) & E
    v = 5: ReDim v(1) As String: W "of 5: " & Show(v) & E
    v = 5: ReDim Preserve v(1): W "Preserve of 5: " & Show(v) & E
    v = Empty: ReDim Preserve v(1): W "Preserve of Empty: " & Show(v) & E
    v = Empty: ReDim Preserve v(1) As Long: W "Preserve of Empty As Long: " & Show(v) & E
    Set v = NewThing(1): ReDim v(1): W "of an object: " & Show(v) & E
    v = i: v(1) = 3: ReDim Preserve v(1 To 2) As Integer: W "lower bound: " & Show(v) & E
    ReDim Preserve v(1 To 2, 1): W "more dimensions:" & E & Show(v)
    ReDim v(1 To 2, 1) As Integer: v(1, 0) = 1: v(2, 0) = 2: v(1, 1) = 3
    ReDim Preserve v(1 To 2, 2) As Integer: W "2 dims: " & Show(v) & E
    ReDim Preserve v(1 To 3, 2) As Integer: W "first dim:" & E
    ReDim v(3 To 1): W "upper below lower:" & E & Show(v)
#If UBE Then
    ReDim v(2) As Thing
#Else
    ReDim v(2) As Object
#End If
    Set v(1) = NewThing(6): W "As Object: " & Show(v) & E
    ReDim v(2) As Thing: Set v(1) = NewThing(6): W "As Thing: " & Show(v) & E
    k = 2: ReDim v(k * 2): W "bounds: " & LBound(v) & UBound(v) & E
End Sub

Private Sub Erases()
    Dim v As Variant, a(1) As Integer
    On Error Resume Next
    v = Array(1, 2): Erase v: W "Array: " & TypeName(v) & VarType(v) & IsEmpty(v) & E
    k1 v
    v = a: Erase v: W "Integer(): " & TypeName(v) & VarType(v) & IsEmpty(v) & E
    v = 5: Erase v: W "5:" & E & Show(v)
    v = Empty: Erase v: W "Empty:" & E & Show(v)
    v = "s": Erase v: W "text:" & E & Show(v)
    v = Array(1): Erase v: Erase v: W "twice:" & E & TypeName(v)
    v = Array(1): Erase v: ReDim v(1): W "then ReDim: " & Show(v) & E
End Sub

Private Sub k1(ByVal V As Variant)
    Dim n As Long
    On Error Resume Next
    n = UBound(V): W "UBound after:" & E
    n = V(0): W "element after:" & E
End Sub

Private Sub Each1()
    Dim v As Variant, x As Variant, y As Variant, s As String, a(1 To 2, 1 To 2) As Integer, t(2) As String, l() As Long, n As Long
    On Error Resume Next
    For Each x In Array(1, "b", 2.5): s = s & Show(x) & " ": Next
    W "Array: " & s & "after " & Show(x) & E
    a(1, 1) = 1: a(2, 1) = 2: a(1, 2) = 3: a(2, 2) = 4
    s = "": For Each x In a: s = s & Show(x): x = 0: Next x
    W "order: " & s & a(1, 1) & E
    t(1) = "one"
    s = "": For Each x In t: s = s & Show(x): Next
    W "strings: " & s & E
    s = "none": x = 5: For Each x In Array(): s = "one": Next
    W "empty: " & s & Show(x) & E
    v = Array(1, 2, 3)
    s = "": For Each x In v: s = s & x: If x = 1 Then v(1) = 20
    Next
    W "changed: " & s & E
    s = "": For Each x In v: s = s & x: For Each y In v: s = s & "." & y: Next: Next
    W "nested: " & s & E
    s = "": For Each x In v: s = s & x: If x = 20 Then Exit For
    Next
    W "Exit For: " & s & Show(x) & E
    ReDim v(1): W "then ReDim:" & E
    v = Array(1, 2)
    s = "": For Each x In v: ReDim v(5): s = s & E & x: Next
    W "ReDim inside: " & s & Show(v)
    s = "": For Each x In v: Erase v: s = s & E & x: Next
    W "Erase inside: " & s & Show(v)
    s = "": For Each x In v: ReDim Preserve v(5): s = s & E & x: Next
    W "Preserve inside: " & s & Show(v)
    ReDim l(1): l(1) = 4
    s = "": For Each x In l: ReDim l(5): s = s & E & x: Next
    W "ReDim typed: " & s & Show(l)
    s = "": For Each x In l: l = Longs(): s = s & E & x: Next
    W "assign typed: " & s & Show(l)
    For Each x In Array(1, 2, 3)
        n = n + x
        If x = 2 Then n = n + 1 \ (x - 2)
        n = n + 100
    Next
    W "error inside: " & n & E
    s = "": For Each x In Longs(): s = s & x & " ": Next
    W "function: " & s & E
    mCalls = 0: s = "": For Each x In Made(): s = s & Show(x): Next
    W "once: " & mCalls & s & E
    s = "": For Each x In Array(NewThing(1), Nothing): s = s & Show(x) & IsObject(x): Next
    W "objects: " & s & E
End Sub

Private Sub Each2()
    Dim v As Variant, x As Variant, s As String, l() As Long, o As Thing
    On Error Resume Next
    s = "in": For Each x In v: s = s & "?": Next: W "of Empty:" & E & s
    v = 5: For Each x In v: s = s & "?": Next: W "of 5:" & E & s
    v = Null: For Each x In v: s = s & "?": Next: W "of Null:" & E & s
    v = "ab": For Each x In v: s = s & "?": Next: W "of text:" & E & s
    s = "in": For Each x In l: s = s & "?": Next: W "no array:" & E & s
    Set v = NewThing(1)
    s = "in": For Each x In v: s = s & "?": Next: W "of an object:" & E & s
    Set v = Nothing
    s = "in": For Each x In v: s = s & "?": Next: W "of Nothing:" & E & s
End Sub

Private Sub Each3()
    Dim x As Variant, l() As Long, k As Long
    On Error GoTo Bad
    ReDim l(2)
    For Each x In l
        k = k + 1
        If k = 2 Then GoTo Out
    Next
Out:
    ReDim l(4)
    W "GoTo out: " & UBound(l)
    ReDim l(2): k = 0
    For Each x In l
        k = 1 \ k
    Next
    Exit Sub
Bad:
    W "handler: e" & Err.Number
    Resume Next2
Next2:
    On Error Resume Next
    ReDim l(6): W "ReDim after an error:" & E & UBound(l)
End Sub

Private Sub Each4()
    Dim l() As Long, x As Variant
    On Error Resume Next
    ReDim mA(2): mA(0) = 1: mA(1) = 2: mA(2) = 3
    Leaves
    ReDim mA(3): W "after leaving:" & E & UBound(mA)
    mV = Array(1, 2, 3)
    For Each x In mV: mV = 5: W "assign inside:" & E & Show(mV) & Show(x): Next
    mV = Array(1, 2)
    For Each x In mV: mV = Array(7, 8, 9): W "assign array inside:" & E & Show(mV) & Show(x): Next
    mV = Array(1, 2)
    For Each x In mV: Set mV = NewThing(3): W "Set inside:" & E & Show(mV) & Show(x): Next
End Sub

Private Sub Leaves()
    Dim x As Variant
    For Each x In mA
        If x = 2 Then Exit Sub
    Next
End Sub

Private Sub ToByRef(ByRef V As Variant, ByVal What As Long)
    On Error Resume Next
    Select Case What
    Case 1: ReDim mV(5): W "ReDim:" & E
    Case 2: Erase mV: W "Erase:" & E
    Case 3: mV = 5: W "assign:" & E & TypeName(mV)
    Case 4: mV = Array(4, 5): W "assign array:" & E & Show(mV)
    Case 5: Set mV = NewThing(2): W "Set:" & E & TypeName(mV)
    End Select
    V = "stored": W "store:" & E
End Sub

Private Sub Locks()
    Dim k As Long
    For k = 1 To 5
        mV = Array(1, 2, 3)
        ToByRef mV(1), k
        W "lock " & k & ": " & Show(mV)
    Next
End Sub

Private Sub Bytes()
    Dim b() As Byte, s As String, v As Variant, b2() As Byte, two() As Byte, l() As Long, n As Long
    On Error Resume Next
    s = "Ab" & ChrW$(8364): b = s: W "bytes: " & Show(b) & E
    s = b: W "text: " & s & Len(s) & E
    b(0) = 66: s = b: W "changed: " & s & E
    ReDim b(2): b(0) = 65: b(2) = 67: s = b: W "odd: " & LenB(s) & Len(s) & E
    b = "": W "empty: " & LBound(b) & UBound(b) & E
    s = b: W "of empty: " & Len(s) & E
    s = "x": s = b2: W "of none: [" & s & "]" & E
    b = "hi": v = b: s = v: W "of Variant: " & s & CStr(v) & (v & "!") & E
    W "is: " & TypeName(v) & E
    v = "yo": b = v: W "Variant text: " & Show(b) & E
    v = 5: b = v: W "Variant 5:" & E
    v = Array(1): b = v: W "Variant Array:" & E
    v = Empty: b = v: W "Variant Empty:" & E
    v = Null: b = v: W "Variant Null:" & E
    ReDim two(1, 1): v = two: s = v: W "2 dims:" & E
    s = "k": s = two: W "2 dims typed:" & E & s
    ReDim l(1): v = l: s = v: W "Long():" & E
    n = v: W "number:" & E
    v = b: W "Byte() text " & (v = "yo") & E
    W "Len " & Len(CStr(b)) & E
End Sub

Private Sub Operators()
    Dim v As Variant, r As Variant, n As Long
    On Error Resume Next
    v = Array(1, 2)
    r = v + 1: W "+:" & E
    r = v & "x": W "&:" & E
    r = (v = 1): W "=:" & E
    r = (v = v): W "= itself:" & E
    r = Not v: W "Not:" & E
    r = -v: W "-:" & E
    If v Then W "true" Else W "false"
    W "If:" & E
    n = v: W "Long:" & E
    r = CStr(v): W "CStr:" & E
    r = v Is Nothing: W "Is:" & E
    r = v + Null: W "Null:" & E
End Sub

Sub Main(): Console.Show
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1: Close #1
#End If
    W "-- making": Making
    W "-- typed": Typed
    W "-- back": Back
    W "-- indexing": Indexing
    W "-- storing": Storing
    W "-- fields": Fields
    W "-- redims": Redims
    W "-- erases": Erases
    W "-- each": Each1: Each2: Each3: Each4
    W "-- locks": Locks
    W "-- bytes": Bytes
    W "-- operators": Operators
    W "-- base 1": BaseOne
#If UBE Then
#Else
#End If
End Sub
