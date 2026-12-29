Attribute VB_Name = "MidVar"
Option Explicit
' The Mid statement on Variants. VB6 and UBE compile this same file (with Thing.cls and AnyThing.cls), and their outputs
' are compared (vb6-lang/measure/m113-mid-variants holds VB6's).
Private Type Rec
    Any As Variant
    Name As String
End Type
Private mV As Variant

Public Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Open App.Path & "\results.txt" For Append As #1: Print #1, Text: Close #1
#End If
End Sub

Private Function Sh(ByVal V As Variant) As String
    If IsObject(V) Then Sh = "object": Exit Function
    If VarType(V) < 2 Or VarType(V) >= 8192 Then Sh = TypeName(V) Else Sh = TypeName(V) & " [" & V & "]"
End Function

Private Sub Pad(ByVal Name As String, ByVal V As Variant)
    Dim c As Variant
    On Error Resume Next
    c = V: LSet V = "xy"
    W "LSet " & Name & ": e" & Err.Number & " " & Sh(V)
    Err.Clear: RSet c = "xy"
    W "RSet " & Name & ": e" & Err.Number & " " & Sh(c)
End Sub

Private Sub PadReference(ByVal Name As String, V As Variant)
    On Error Resume Next
    LSet V = 7
    W "LSet ref " & Name & ": e" & Err.Number & " " & Sh(V)
End Sub

Private Sub Change(ByVal Name As String, ByVal V As Variant)
    On Error Resume Next
    Mid(V, 2, 1) = "x"
    W Name & ": e" & Err.Number & " " & Sh(V)
End Sub

Private Sub ByReference(ByVal Name As String, V As Variant)
    On Error Resume Next
    Mid(V, 2) = "yz"
    W "ref " & Name & ": e" & Err.Number & " " & Sh(V)
End Sub

Private Function Other() As String
    mV = "changed"
    Other = "OTHER"
End Function

Sub Main(): Console.Show
    Dim v As Variant, w1 As Variant, a(1 To 2) As Variant, r As Rec, s As String, n As Long, t As New Thing, y As New AnyThing, i As Integer
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1: Close #1
#End If
    t.Value = 345: y.Value = "text"
    Change "String", "hello"
    Change "Long", 12345
    Change "Double", 1234.5 * 2
    Change "True", True
    Change "Empty", Empty
    Change "Null", Null
    Change "Blank", ""
    Change "One", "a"
    Change "Error", CVErr(5)
    Change "Array", Array(1, 2)
    Change "Thing", t
    Change "AnyThing", y
    W "after: " & t.Value & y.Value
    v = "hello": ByReference "Variant", v: W Sh(v)
    v = 12345: ByReference "Variant number", v: W Sh(v)
    s = "hello": ByReference "String", s: W s
    n = 12345: ByReference "Long", n: W CStr(n)
    a(1) = "hello": ByReference "element", a(1): W Sh(a(1))
    r.Any = "hello": ByReference "member", r.Any: W Sh(r.Any)
    r.Name = "hello": ByReference "String member", r.Name: W r.Name
    ByReference "value", "hello" & n
    a(2) = "abcdef": i = 2: Mid(a(i), 3, 2) = "XYZ": W Sh(a(2))
    r.Any = 777: Mid$(r.Any, 1, 1) = "8": W Sh(r.Any)
    v = "abcdef": w1 = 99: Mid(v, 2, 3) = w1: W Sh(v)
    v = "abcdef": w1 = 2: Mid(v, w1, w1) = "PQRS": W Sh(v)
    v = "abcdef": Mid(v, 4) = v: W Sh(v)
    v = 5.5: Mid(v, 1, 1) = 7: W VarType(v) & Left$(v, 1)
    Pad "String", "hello": Pad "Long", 12345: Pad "Empty", Empty: Pad "Null", Null: Pad "one", "a": Pad "Thing", t
    v = "hello": PadReference "Variant", v: s = "hello": PadReference "String", s: n = 12345: PadReference "Long", n
    v = Array("abc", 5): Mid(v(0), 2, 1) = "x": Mid(v(1), 1) = "7": LSet v(0) = "q": W v(0) & "|" & v(1)
    On Error Resume Next
    v = "abcdef": Mid(v, 2) = Null: W "Null: e" & Err.Number & " " & Sh(v): Err.Clear
    v = 123: Mid(v, 0) = "x": W "start 0: e" & Err.Number & " " & Sh(v): Err.Clear
    v = 123: Mid(v, 5) = "x": W "start 5: e" & Err.Number & " " & Sh(v): Err.Clear
    v = 123: Mid(v, 1, -1) = "x": W "length -1: e" & Err.Number & " " & Sh(v): Err.Clear
    mV = "123456": Mid(mV, 2) = Other(): W "changed by the value: e" & Err.Number & " " & Sh(mV): Err.Clear
End Sub
