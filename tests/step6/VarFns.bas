Attribute VB_Name = "VarFns"
Option Explicit
' The Variant forms of the library's functions: every kind of value through every function. VB6 and UBE compile this same
' file (with Thing.cls and AnyThing.cls), and their outputs are compared (vb6-lang/measure/m112-variant-functions holds
' VB6's). Dates come with the Date type.
Private Const LAST As Long = 26
Private mV(1 To LAST) As Variant
Private mName(1 To LAST) As String
Private mCount As Long

Public Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function Dots(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        If Mid$(Text, i, 1) = "," Then Mid$(Text, i, 1) = "."
    Next
    Dots = Text
End Function

Private Function Sh(ByVal V As Variant) As String
    Dim s As String, i As Long
    If IsObject(V) Then Sh = "obj": Exit Function
    If VarType(V) >= 8192 Then
        s = "{"
        For i = LBound(V) To UBound(V): s = s & V(i) & ";": Next
        Sh = s & "}": Exit Function
    End If
    If VarType(V) < 2 Or VarType(V) = 10 Then Sh = TypeName(V): Exit Function
    If VarType(V) = 11 Then
        If V Then Sh = "True" Else Sh = "False"
        Exit Function
    End If
    s = V
    If VarType(V) = 8 Then Sh = "[" & Dots(s) & "]" Else Sh = Left$(TypeName(V), 3) & " " & Dots(s)
End Function

Private Sub Add(ByVal Name As String, ByVal V As Variant)
    mCount = mCount + 1
    mName(mCount) = Name
    If IsObject(V) Then Set mV(mCount) = V Else mV(mCount) = V
End Sub

Private Function Missed(Optional ByVal V As Variant) As Variant
    Missed = V
End Function

Private Function Any1(ByVal V As Variant) As AnyThing
    Set Any1 = New AnyThing
    Any1.Value = V
End Function

Private Sub Fill()
    Dim t As New Thing, b(0 To 3) As Byte, p As String
    p = Mid$(CStr(0.5), 2, 1)
    t.Value = 12
    Add "Empty", Empty
    Add "Null", Null
    Add "Integer", CInt(-12)
    Add "Long", CLng(100000)
    Add "Single", CSng(2.5)
    Add "Double", CDbl(-1234.5)
    Add "Currency", CCur(3.5)
    Add "NumText", "12" & p & "5"
    Add "Text", " a1B "
    Add "Blank", ""
    Add "NoString", vbNullString
    Add "Error5", CVErr(5)
    Add "Missing", Missed()
    Add "True", True
    Add "Decimal", CDec(-7.25)
    Add "Byte", CByte(200)
    Add "Thing12", t
    Add "AnyNull", Any1(Null)
    Add "AnyText", Any1("x1y")
    Add "AnyEmpty", Any1(Empty)
    Add "Nothing", Nothing
    Add "Array", Array(1, "z", 3)
    Add "MinInt", CInt(-32768)
    Add "MinLong", CLng("-2147483648")
    Add "Big", 1E+20
    b(0) = 65: b(2) = 49
    Add "Bytes", b
End Sub

Private Function Fn(ByVal N As Long, V As Variant, Name As String) As Variant
    Select Case N
    Case 1: Name = "Left(v,2)": Fn = Left(V, 2)
    Case 2: Name = "Left(v,-1)": Fn = Left(V, -1)
    Case 3: Name = "Right(v,2)": Fn = Right(V, 2)
    Case 4: Name = "Right(v,-1)": Fn = Right(V, -1)
    Case 5: Name = "Mid(v,2)": Fn = Mid(V, 2)
    Case 6: Name = "Mid(v,2,1)": Fn = Mid(V, 2, 1)
    Case 7: Name = "Mid(v,0)": Fn = Mid(V, 0)
    Case 8: Name = "LTrim(v)": Fn = LTrim(V)
    Case 9: Name = "RTrim(v)": Fn = RTrim(V)
    Case 10: Name = "Trim(v)": Fn = Trim(V)
    Case 11: Name = "UCase(v)": Fn = UCase(V)
    Case 12: Name = "LCase(v)": Fn = LCase(V)
    Case 13: Name = "Len(v)": Fn = CLng(0) + Len(V)
    Case 14: Name = "LenB(v)": Fn = LenB(V)
    Case 15: Name = "InStr(v,1)": Fn = InStr(V, "1")
    Case 16: Name = "InStr(a1b,v)": Fn = InStr("a1b", V)
    Case 17: Name = "InStr(1,v,1)": Fn = InStr(1, V, "1")
    Case 18: Name = "InStr(0,v,1)": Fn = InStr(0, V, "1")
    Case 19: Name = "InStr(3,ab,v)": Fn = InStr(3, "ab", V)
    Case 20: Name = "Str(v)": Fn = Str(V)
    Case 21: Name = "Hex(v)": Fn = Hex(V)
    Case 22: Name = "Oct(v)": Fn = Oct(V)
    Case 23: Name = "Int(v)": Fn = Int(V)
    Case 24: Name = "Fix(v)": Fn = Fix(V)
    Case 25: Name = "Abs(v)": Fn = Abs(V)
    Case 26: Name = "Sgn(v)": Fn = Sgn(V)
    Case 27: Name = "Round(v)": Fn = Round(V)
    Case 28: Name = "Round(v,1)": Fn = Round(V, 1)
    Case 29: Name = "Round(v,-1)": Fn = Round(V, -1)
    Case 30: Name = "String(2,v)": Fn = String(2, V)
    Case 31: Name = "String(-1,v)": Fn = String(-1, V)
    Case 32: Name = "Left$(v,2)": Fn = Left$(V, 2)
    Case 33: Name = "Right$(v,2)": Fn = Right$(V, 2)
    Case 34: Name = "Mid$(v,2)": Fn = Mid$(V, 2)
    Case 35: Name = "Trim$(v)": Fn = Trim$(V)
    Case 36: Name = "UCase$(v)": Fn = UCase$(V)
    Case 37: Name = "Str$(v)": Fn = Str$(V)
    Case 38: Name = "Hex$(v)": Fn = Hex$(V)
    Case 39: Name = "Oct$(v)": Fn = Oct$(V)
    Case 40: Name = "String$(2,v)": Fn = String$(2, V)
    Case 41: Name = "Asc(v)": Fn = Asc(V)
    Case 42: Name = "AscW(v)": Fn = AscW(V)
    Case 43: Name = "StrReverse(v)": Fn = StrReverse(V)
    Case 44: Name = "Val(v)": Fn = Val(V)
    Case 45: Name = "Sqr(v)": Fn = Sqr(V)
    Case 46: Name = "Cos(v)": Fn = Round(Cos(V), 9)
    Case 47: Name = "Replace(v,1,_)": Fn = Replace(V, "1", "_")
    Case 48: Name = "Replace(a1,1,v)": Fn = Replace("a1", "1", V)
    Case 49: Name = "InStrRev(v,1)": Fn = InStrRev(V, "1")
    Case 50: Name = "Join(v,-)": Fn = Join(V, "-")
    Case 51: Name = "Split(v,1)": Fn = Split(V, "1")
    Case 52: Name = "IIf(v,1,2)": Fn = IIf(V, 1, 2)
    Case 53: Name = "Choose(v,a,b)": Fn = Choose(V, "a", "b")
    Case 54: Name = "Switch(v,y,True,n)": Fn = Switch(V, "y", True, "n")
    Case 55: Name = "Left(abc,v)": Fn = Left("abc", V)
    Case 56: Name = "Mid(abc,v)": Fn = Mid("abc", V)
    Case 57: Name = "Mid(abc,1,v)": Fn = Mid("abc", 1, V)
    Case 58: Name = "InStr(v,aba,a)": Fn = InStr(V, "aba", "a")
    Case 59: Name = "Round(2.345,v)": Fn = Round(2.375, V)
    Case 60: Name = "Len(Space(v))": Fn = CLng(Len(Space(V)))
    Case 61: Name = "Chr(v)": Fn = Chr(V)
    Case 62: Name = "Partition(v,0,100,10)": Fn = Partition(V, 0, 100, 10)
    Case 63: Name = "Partition(5,v,100,10)": Fn = Partition(5, V, 300, 10)
    Case 64: Name = "UCase(Trim(Left(v,3)))": Fn = UCase(Trim(Left(V, 3)))
    Case 65: Name = "Len(v & x)": Fn = Len(V & "x")
    Case 66: Name = "Abs(-v)": Fn = Abs(-V)
    End Select
End Function

Private Sub Table()
    Dim n As Long, i As Long, r As Variant, nm As String
    On Error Resume Next
    For n = 1 To 66
        nm = ""
        For i = 1 To mCount
            r = "?"
            Err.Clear
            r = Fn(n, mV(i), nm)
            If i = 1 Then W "== " & nm
            If Err.Number <> 0 Then W mName(i) & ": e" & Err.Number Else W mName(i) & ": " & Sh(r)
        Next
    Next
End Sub

Private Function Tell(ByVal N As Long) As Long
    W "  part " & N
    Tell = N
End Function

Private Sub Others()
    Dim t As New Thing, n As Long, v As Variant, s As String, i As Integer, d As Double, o As AnyThing, a As AnyThing, b As Boolean
    On Error Resume Next
    t.Value = 345: n = 98765: d = 2.5: i = -3
    W Sh(Left(n, 2)) & Sh(Left$(n, 2)) & Sh(Right(n, 2)) & Sh(Mid(n, 2, 2)) & Sh(Trim(i)) & Sh(UCase(True)) & Sh(LCase$(True))
    W Sh(Left(t, 2)) & Sh(Left$(t, 2)) & Sh(Abs(t)) & Sh(Str(t)) & Sh(Hex(t)) & Sh(Round(t)) & Sh(InStr(t, 4)) & Sh(InStr(n, 7))
    W Sh(Replace(n, 7, 1)) & Sh(StrReverse(n)) & Sh(InStrRev(n, 8)) & Sh(Asc(n)) & Sh(Val(n)) & Sh(Mid(d, 2 + 1))
    v = Null
    s = "kept": Err.Clear: s = Left(v, 1): W "Null to String: e" & Err.Number & " " & s: Err.Clear
    n = 7: n = Len(v): W "Null to Long: e" & Err.Number & " " & n: Err.Clear
    If Len(v) > 0 Then W "Len(Null) > 0" Else W "not Len(Null) > 0"
    If Len(v) = 0 Then W "Len(Null) = 0" Else W "not Len(Null) = 0"
    v = "hello"
    For n = 1 To Len(v): s = s & "." & Mid(v, n, 1): Next
    W s
    W Sh(Left(Length:=2, String:=v)) & Sh(Mid(Start:=2, String:=v, Length:=3)) & Sh(String(Character:=v, Number:=2)) & Sh(Round(Number:=2.6))
    W Sh(IIf(TruePart:=Tell(1), Expression:=Tell(3) > 2, FalsePart:=Tell(2)))
    W Sh(IIf(False, Tell(1), Tell(2)))
    Set a = Any1("in"): Set o = Nothing
    Set o = IIf(True, a, Nothing): W "Set from IIf: e" & Err.Number & " " & (o Is a): Err.Clear
    Set o = Choose(2, Nothing, a): W "Set from Choose: e" & Err.Number & " " & (o Is a): Err.Clear
    Set o = Switch(False, Nothing, True, a): W "Set from Switch: e" & Err.Number & " " & (o Is a): Err.Clear
    v = 5: v = IIf(True, a, Nothing): W "Let from IIf: e" & Err.Number & " " & Sh(v): Err.Clear
    v = IIf(True, Empty, 1): W Sh(v)
    v = 5: v = Switch(): W "Switch(): e" & Err.Number & " " & Sh(v): Err.Clear
    v = 5: v = Switch(True): W "Switch(True): e" & Err.Number & " " & Sh(v): Err.Clear
    v = 5: v = Switch(True, 1, "x", 2): W "Switch(True, 1, x, 2): e" & Err.Number & " " & Sh(v): Err.Clear
    v = 5: v = Switch("x", 1, True, 2): W "Switch(x, 1, True, 2): e" & Err.Number & " " & Sh(v): Err.Clear
    v = 5: v = Switch(Null, 1, False, 2): W "Switch none: e" & Err.Number & " " & Sh(v): Err.Clear
    v = 5: v = Choose(1): W "Choose(1): e" & Err.Number & " " & Sh(v): Err.Clear
    v = 5: v = Choose(2, 1, , 3): W "Choose left out: e" & Err.Number & " " & Sh(v): Err.Clear
    v = Choose(3, Tell(1), Tell(2), Tell(3)): W Sh(v)
    v = Array(1, 2.5, "x", True, Empty): W Dots(Join(v, "|")) & "<" & Join(Array(), "|") & ">"
    v = Array(1, Null): s = Join(v): W "Join with Null: e" & Err.Number: Err.Clear
    v = Split("a b c"): W Join(v, "+") & TypeName(v) & Join(Split("x-y", "-"))
    b = IIf(3 > 2, False, True): W "b " & b
    For n = -15 To 315 Step 55: W Sh(Partition(n, 0, 300, 25)) & Sh(Partition(n, 100, 199, 10)) & Sh(Partition(n, 0, 20, 100)): Next
    W Sh(Partition(5, 0, 0, 1)) & "e" & Err.Number: Err.Clear
    W Sh(Partition(5, 0, 10, 0)) & "e" & Err.Number: Err.Clear
    W Sh(Partition(5, -1, 10, 1)) & "e" & Err.Number: Err.Clear
    W Sh(Partition(5, 0, 10, 1)) & Sh(Partition(1000, 0, 999, 5)) & Sh(Partition(999, 0, 999, 7)) & Sh(Partition(0, 1, 10, 1))
End Sub

Sub Main(): Console.Show
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Fill
    Table
    W "== others"
    Others
#If UBE Then
#Else
    Close #1
#End If
End Sub
