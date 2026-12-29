Attribute VB_Name = "VarStore"
Option Explicit
' What a Variant holds: VB6 and UBE compile this same file (with Thing.cls), and their outputs are compared
' (vb6-lang/measure/m105-variant-values holds VB6's).
Private Type Rec
    N As Long
    V As Variant
    A(1 To 2) As Variant
    S As String
End Type

Private mV
Private mA(1 To 3) As Variant
Private mR As Rec

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function E() As String
    If Err.Number <> 0 Then E = "e" & Err.Number
    Err.Clear
End Function

Private Function YN(ByVal B As Boolean) As String
    If B Then YN = "Y" Else YN = "n"
End Function

' The type words of a Variant: name, number, and IsEmpty, IsNull, IsNumeric, IsObject, IsError.
Private Function Kind(ByVal V As Variant) As String
    Kind = TypeName(V) & " " & VarType(V) & " " & YN(IsEmpty(V)) & YN(IsNull(V)) & YN(IsNumeric(V)) & YN(IsObject(V)) & YN(IsError(V))
End Function

' A Variant assigned to a variable of every type.
Private Sub Out(ByVal Title As String, V As Variant)
    Dim b As Boolean, y As Byte, i As Integer, l As Long, f As Single, d As Double, c As Currency, s As String, x As Variant
    Dim r As String
    On Error Resume Next
    W Title & ": " & Kind(V) & " " & E()
    b = V: r = r & " B " & YN(b) & E()
    y = V: r = r & " Y" & Str$(y) & E()
    i = V: r = r & " I" & Str$(i) & E()
    l = V: r = r & " L" & Str$(l) & E()
    f = V: r = r & " F" & Str$(f) & E()
    d = V: r = r & " D" & Str$(d) & E()
    c = V: r = r & " C" & Str$(c) & E()
    s = "?": s = V: r = r & " S [" & s & "]" & E()
    x = V: r = r & " V " & TypeName(x) & E()
    W "  =" & r
    r = ""
    b = False: y = 0: i = 0: l = 0: f = 0: d = 0: c = 0
    b = CBool(V): r = r & " B " & YN(b) & E()
    y = CByte(V): r = r & " Y" & Str$(y) & E()
    i = CInt(V): r = r & " I" & Str$(i) & E()
    l = CLng(V): r = r & " L" & Str$(l) & E()
    f = CSng(V): r = r & " F" & Str$(f) & E()
    d = CDbl(V): r = r & " D" & Str$(d) & E()
    c = CCur(V): r = r & " C" & Str$(c) & E()
    s = "?": s = CStr(V): r = r & " S [" & s & "]" & E()
    x = Empty: x = CVar(V): r = r & " V " & TypeName(x) & E()
    W "  c" & r
End Sub

Private Function Give(ByVal Which As Long) As Variant
    Select Case Which
    Case 1: Give = 5
    Case 2: Give = "text"
    Case 3: Give = Null
    Case 4: Set Give = New Thing
    Case 5: Give = True
    End Select
End Function

Private Function GiveNoAs(ByVal A, B)
    GiveNoAs = A
    B = "changed"
    A = 0
End Function

Private Sub ByV(ByVal V As Variant)
    V = "inside"
End Sub

Private Sub ByR(V As Variant)
    V = CByte(7)
End Sub

Private Sub Places()
    Dim v As Variant, u As Variant, a(0 To 2) As Variant, r As Rec, q As Rec, t As Thing, i As Long, d() As Variant
    Dim r2 As String
    On Error Resume Next
    W "none " & Kind(v) & " " & Kind(mV) & " " & Kind(a(1)) & " " & Kind(r.V) & " " & Kind(mA(2)) & " " & Kind(mR.A(1))
    v = "abc": u = v: v = "def"
    W "copy " & CStr(u) & CStr(v)
    v = v
    W "self " & CStr(v)
    a(0) = 1: a(1) = "x": a(2) = 2.5: mA(3) = 7@
    W "arr " & Kind(a(0)) & "|" & Kind(a(1)) & "|" & Kind(a(2)) & "|" & Kind(mA(3))
    r.V = "rv": r.A(2) = 9&: r.S = "s"
    q = r
    r.V = Empty: r.A(2) = "gone"
    W "rec " & CStr(q.V) & CStr(q.A(2)) & q.S & " " & Kind(r.V) & " " & CStr(r.A(2))
    mR = q
    W "mrec " & CStr(mR.V) & CStr(mR.A(2))
    ReDim d(1 To 2)
    d(1) = "one": d(2) = True
    ReDim Preserve d(1 To 3)
    W "redim " & CStr(d(1)) & " " & CStr(d(2)) & " " & Kind(d(3))
    Erase a
    W "erase " & Kind(a(1))
    For i = 0 To 5
        If i = 4 Then Set v = Give(i) Else v = Give(i)
        W "give" & Str$(i) & " " & Kind(v) & " " & E()
    Next
    v = Give(4)
    W "let of object " & Kind(v) & " " & E()
    u = 3: v = GiveNoAs(u, a(1))
    W "noas " & CStr(v) & CStr(u) & CStr(a(1)) & " " & E()
    v = "outside": ByV v: W "byval " & CStr(v)
    ByR v: W "byref " & Kind(v)
    ByV 5: ByR 5: ByR "x" & 1: W "literal " & E()
    Set t = New Thing
    t.Value = 41
    Set v = t
    W "set " & Kind(v) & " " & YN(v Is t) & YN(v Is Nothing) & " " & E()
    u = v
    W "let " & Kind(u) & " " & CStr(u) & " " & E()
    Set u = v
    Set v = Nothing
    W "nothing " & Kind(v) & " " & E()
    r2 = "?": r2 = v: W "nothing as text " & r2 & " " & E()
    i = 77: i = u: W "default " & Str$(i) & " " & E()
    Set t = Nothing
    Set t = u
    W "back " & Str$(t.Value) & " " & E()
    v = 5
    Set t = v
    W "set from number " & E()
    u = 1
    Set u = Nothing
    Set t = u
    W "set nothing " & YN(t Is Nothing) & " " & E()
End Sub

Sub Main(): Console.Show
    Dim v As Variant, y As Byte, i As Integer, l As Long, f As Single, d As Double, c As Currency, b As Boolean
    Dim s As String, fx As String * 3, t As Thing, n As String
    #If UBE Then
    #Else
    Open App.Path & "\results.txt" For Output As #1
    #End If
    Out "unset", v
    v = Empty: Out "Empty", v
    v = Null: Out "Null", v
    y = 200: v = y: Out "Byte", v
    i = -300: v = i: Out "Integer", v
    v = 5: Out "literal 5", v
    v = 40000: Out "literal 40000", v
    v = -1: Out "literal -1", v
    v = &HFFFF: Out "literal &HFFFF", v
    l = 70000: v = l: Out "Long", v
    l = -2147483647: v = l: Out "Long low", v
    f = 2: v = f: Out "Single", v
    v = 250#: Out "Double", v
    v = 1E+20: Out "Double large", v
    v = 1E+300: Out "Double huge", v
    d = -7: v = d: Out "Double -7", v
    c = 12: v = c: Out "Currency", v
    v = 922337203685477@: Out "Currency large", v
    b = True: v = b: Out "Boolean", v
    v = False: Out "False", v
    s = "123": v = s: Out "String 123", v
    v = "": Out "String empty", v
    v = n: Out "String null", v
    v = " 12 ": Out "String blanks", v
    v = "abc": Out "String abc", v
    v = "true": Out "String true", v
    v = "&H10": Out "String &H10", v
    v = "70000": Out "String 70000", v
    fx = "4": v = fx: Out "fixed", v
    v = CVErr(5): Out "CVErr 5", v
    v = CVErr(0): Out "CVErr 0", v
    v = CVErr(65535): Out "CVErr 65535", v
    On Error Resume Next
    v = 1: v = CVErr(65536): W "CVErr 65536 " & Kind(v) & " " & E()
    v = CVErr(-1): W "CVErr -1 " & Kind(v) & " " & E()
    ' halves are rounded to even
    v = 2.5: l = v: i = 0: i = v: W "halves" & Str$(l) & Str$(i)
    v = 3.5@: l = v: i = v: W "halves" & Str$(l) & Str$(i)
    Set t = New Thing: t.Value = 41
    Set v = t: Out "Thing", v
    Set v = Nothing: Out "Nothing", v
    W Kind(5) & "|" & Kind("a") & "|" & Kind(y) & "|" & Kind(Null) & "|" & Kind(Empty) & "|" & Kind(t)
    W TypeName(y) & VarType(l) & TypeName(s) & YN(IsNumeric(s)) & YN(IsNumeric("x")) & YN(IsEmpty(s)) & YN(IsNull(l)) & YN(IsObject(t)) & YN(IsObject(l)) & YN(IsNumeric("1,000")) & YN(IsNumeric(""))
    W TypeName(t) & VarType(t) & TypeName(Nothing) & YN(IsObject(Nothing)) & " " & E()
    Places
    Objects
End Sub

' TypeOf with a Variant, and what a Property Let and Set with a Variant parameter get.
Private Sub Objects()
    Dim v As Variant, u As Variant, t As Thing, o As Thing
    On Error Resume Next
    Set t = New Thing: t.Value = 7
    Set o = New Thing: o.Value = 8
    Set v = t
    W "TypeOf " & YN(TypeOf v Is Thing)
    v = 5: W "number " & YN(TypeOf v Is Thing)
    W "number " & E()
    v = "x": W "text " & YN(TypeOf v Is Thing)
    W "text " & E()
    v = Empty: W "Empty " & YN(TypeOf v Is Thing)
    W "Empty " & E()
    v = Null: W "Null " & YN(TypeOf v Is Thing)
    W "Null " & E()
    Set v = Nothing: W "Nothing " & YN(TypeOf v Is Thing)
    W "Nothing " & E()
    t.Given = 5: W t.Seen & " " & E()
    t.Given = o: W t.Seen & " " & E()
    Set v = o
    t.Given = v: W t.Seen & " " & E()
    Set t.Given = o: W t.Seen & " " & E()
    Set t.Given = v: W t.Seen & " " & E()
    v = 5: t.Seen = ""
    Set t.Given = v: W t.Seen & " " & E()
    Set v = t
    v = v: W Kind(v) & " " & E()
    t.Kept = o: W "field = object " & Kind(t.Kept) & " " & E()
    Set v = o
    t.Kept = v: W "field = Variant " & Kind(t.Kept) & " " & E()
    Set t.Kept = o: W "Set field " & Kind(t.Kept) & " " & E()
    v = 5
    Set t.Kept = v: W "Set field = number " & Kind(t.Kept) & " " & E()
    u = t.Kept: W "= field " & Kind(u) & " " & E()
    Set u = t.Kept: W "Set = field " & Kind(u) & " " & E()
    Set t.Kept = Nothing
End Sub
