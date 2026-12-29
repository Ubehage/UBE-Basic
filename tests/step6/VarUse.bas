Attribute VB_Name = "VarUse"
Option Explicit
' Variants in UBE beyond what VB6 can be compared with: Public fields, when objects go, Err, LongLong, memory.
Public Gone As Long
Private Bad As Long, Good As Long

Private Type Rec
    N As Byte
    V As Variant
    A(1 To 2) As Variant
End Type

Private Sub Check(ByVal Name As String, ByVal Ok As Boolean)
    If Ok Then
        Good = Good + 1
    Else
        Bad = Bad + 1
        Console.WriteLine "FAILED: " & Name
    End If
End Sub

Private Function Opt(Optional ByVal A As Variant, Optional B As Variant = "dflt") As String
    Opt = TypeName(A) & "/" & CStr(B)
End Function

Private Function Fail(ByVal V As Variant) As Variant
    Dim w As Variant
    w = "held": Fail = "result"
    Err.Raise 1000
End Function

Private Sub Round1()
    Dim v As Variant, u As Variant, a() As Variant, b() As Variant, r As Rec, q As Rec, h As Holder, i As Long
    On Error Resume Next
    v = "some text": u = v: u = Null
    ReDim a(1 To 4)
    a(1) = v: a(2) = 5: Set a(3) = New Holder
    b = a
    ReDim Preserve b(1 To 2)
    r.V = v: Set r.A(1) = New Holder: r.A(2) = "x" & 1
    q = r: r = q
    Set h = New Holder
    h.Any = v
    Set h.Any = New Holder
    v = h.Any
    v = h.Any
    u = Fail("arg" & 2)
    i = v
    v = IsNumeric("no") And IsNumeric("12")
    Erase a
End Sub

Sub Main(): Console.Show
    Dim v As Variant, u As Variant, h As Holder, o As Holder, r As Rec, i As Long, ll As LongLong, a() As Variant
    ll = 5000000000^
    v = ll
    Check "LongLong", TypeName(v) = "LongLong" And VarType(v) = 20 And CStr(v) = "5000000000"
    ll = 0: ll = v
    Check "LongLong back", ll = 5000000000^
    v = i + i
    Check "sum", TypeName(v) = "LongLong"
    Set h = New Holder
    h.Any = "text"
    Check "field let", CStr(h.Any) = "text" And TypeName(h.Any) = "String"
    Set h.Any = New Holder
    Check "field set", TypeName(h.Any) = "Holder" And Gone = 0
    h.Any = 1
    Check "field freed", Gone = 1
    Set v = h
    Set h = Nothing
    Check "kept by the Variant", Gone = 1
    Set u = v
    v = Empty
    Check "kept by the other", Gone = 1
    Set o = u
    u = 5
    Check "kept by the variable", Gone = 1
    Set o = Nothing
    Check "gone", Gone = 2
    Gone = 0
    ReDim a(1 To 3)
    Set a(1) = New Holder: Set a(3) = New Holder
    ReDim Preserve a(1 To 2)
    Check "cut off", Gone = 1
    Erase a
    Check "erased", Gone = 2
    Check "layout", LenB(r) = 80 And Len(r) = 49 And VarPtr(r.V) - VarPtr(r) = 8
    Check "optional", Opt() = "Error/dflt" And Opt(1, 2) = "Integer/2" And Opt(, "b") = "Error/b"
    If Null Then Check "Null is False", False Else Check "Null is False", True
    v = 3
    If v Then Check "3 is True", True Else Check "3 is True", False
    On Error Resume Next
    Err.Raise 7
    Check "Err kept", IsNumeric("x") = False And IsNumeric("1") And Err.Number = 7
    v = "old": Err.Clear
    v = Fail(1)
    Check "failed call", Err.Number = 1000 And CStr(v) = "old"
    Err.Clear
    Set v = u
    Check "Set of a number", Err.Number = 424
    Err.Clear
    Set h = New Holder: Set v = Err
    Set h = v
    Check "Set of another class", Err.Number = 13
    On Error GoTo 0
    v = Empty: Set h = Nothing
    For i = 1 To 200000
        Round1
    Next
    Console.WriteLine Good & " passed, " & Bad & " failed"
End Sub
