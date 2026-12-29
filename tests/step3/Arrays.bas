Attribute VB_Name = "Arrays"
Option Explicit
' Arrays: fixed and dynamic, several dimensions, ReDim [Preserve], Erase, LBound/UBound, errors 9
' and 10, arrays as parameters and results, a = b, String and object elements, threads.

Public ItemsGone As Long
Public Quiet As Boolean
Private Shared(3) As Long        ' made at first use by whichever thread comes first
Private Done As Long
Private Pinned() As Long
Private AutoShared(1) As New ArrItem

Sub Main(): Console.Show
    TestFixed
    TestMulti
    TestKinds
    TestDynamic
    TestPreserve
    TestErrors
    TestByRef
    TestParams
    TestResults
    TestCopy
    TestObjects
    TestFields
    ArrBase.TestBase
    TestThreads
    TestLeak
End Sub

Sub TestFixed()
    Dim a(5) As Long, i As Long, s As String
    Console.WriteLine "fixed " & LBound(a) & " to " & UBound(a) & ", fresh a(3)=" & a(3)
    For i = 0 To 5
        a(i) = i * i
    Next
    For i = LBound(a) To UBound(a)
        s = s & a(i) & " "
    Next
    Console.WriteLine "squares " & s
    Dim r(-2 To 2) As Integer
    r(-2) = -20: r(2) = 20
    Console.WriteLine "range " & LBound(r) & " to " & UBound(r) & ": " & r(-2) & " " & r(0) & " " & r(2)
    Erase a
    Console.WriteLine "after Erase of a fixed array: " & LBound(a) & " to " & UBound(a) & ", a(5)=" & a(5)
End Sub

Sub TestMulti()
    Dim b(1 To 3, 1 To 4) As Long, i As Long, j As Long, s As String
    For i = 1 To 3
        For j = 1 To 4
            b(i, j) = i * 10 + j
        Next
    Next
    For i = 1 To 3
        s = ""
        For j = 1 To 4
            s = s & b(i, j) & " "
        Next
        Console.WriteLine "row " & i & ": " & s
    Next
    Console.WriteLine "dims: " & LBound(b, 1) & "-" & UBound(b, 1) & " x " & LBound(b, 2) & "-" & UBound(b, 2)
    Dim c() As Long
    ReDim c(2, 1 To 2, 3)
    c(2, 2, 3) = 7
    c(0, 1, 0) = 1
    Console.WriteLine "3 dims: " & UBound(c, 1) & " " & LBound(c, 2) & " " & UBound(c, 3) & " " & c(2, 2, 3) & c(0, 1, 0) & c(1, 1, 1)
End Sub

Sub TestKinds()
    ' every element size: Byte 1, Boolean and Integer 2, Long 4, LongLong 8
    Dim by(3) As Byte, bo(3) As Boolean, n(3) As Integer, l(3) As Long, ll(3) As LongLong, i As Long
    For i = 0 To 3
        by(i) = 250 + i
        bo(i) = (i Mod 2 = 1)
        n(i) = -1000 * i
        l(i) = 100000 * i
        ll(i) = 3000000000^ * i
    Next
    For i = 0 To 3
        Console.WriteLine "kinds " & i & ": " & by(i) & " " & bo(i) & " " & n(i) & " " & l(i) & " " & ll(i)
    Next
    Dim st(2) As String
    st(0) = "a"
    st(1) = st(0) & "b"
    st(2) = st(1) & st(1)
    st(1) = st(1) & "!"
    Console.WriteLine "strings " & st(0) & " " & st(1) & " " & st(2) & " [" & st(2) & "]"
End Sub

Sub TestDynamic()
    Dim d() As String, i As Long
    ReDim d(2)
    For i = 0 To 2
        d(i) = "d" & i
    Next
    Console.WriteLine "dynamic " & UBound(d) & ": " & d(0) & d(1) & d(2)
    ReDim d(1 To 4)
    Console.WriteLine "ReDim again " & LBound(d) & " to " & UBound(d) & ", d(1)=[" & d(1) & "]"
    ReDim q(3) As Long
    q(3) = 33
    Console.WriteLine "ReDim of a new name: " & UBound(q) & " " & q(3)
    ReDim d(0 To -1)
    Console.WriteLine "empty: " & LBound(d) & " to " & UBound(d)
    Erase d
    On Error Resume Next
    i = UBound(d)
    Console.WriteLine "UBound after Erase: error " & Err.Number
    Err.Clear
End Sub

Sub TestPreserve()
    Dim p() As String, i As Long, s As String
    ReDim p(2)
    For i = 0 To 2
        p(i) = "p" & i
    Next
    ReDim Preserve p(4)
    p(4) = "p4"
    For i = 0 To 4
        s = s & "[" & p(i) & "]"
    Next
    Console.WriteLine "grown " & s
    ReDim Preserve p(1)
    Console.WriteLine "cut " & UBound(p) & ": " & p(0) & p(1)
    Dim g() As Long
    ReDim g(1 To 2, 1 To 2)
    g(1, 1) = 11: g(2, 1) = 21: g(1, 2) = 12: g(2, 2) = 22
    ReDim Preserve g(1 To 2, 1 To 3)
    g(2, 3) = 23
    Console.WriteLine "2 dims grown: " & g(1, 1) & " " & g(2, 1) & " " & g(1, 2) & " " & g(2, 2) & " " & g(1, 3) & " " & g(2, 3)
    On Error Resume Next
    ReDim Preserve g(1 To 3, 1 To 3)
    Console.WriteLine "Preserve with another first dimension: error " & Err.Number
    Err.Clear
    ReDim Preserve g(1 To 2, 0 To 3)
    Console.WriteLine "Preserve with another lower bound: error " & Err.Number
    Err.Clear
    ReDim Preserve g(1 To 2)
    Console.WriteLine "Preserve with another number of dimensions: error " & Err.Number
    Err.Clear
    Console.WriteLine "g kept: " & UBound(g, 2) & " " & g(2, 3)
End Sub

Sub TestErrors()
    Dim a(5) As Long, b(1 To 2, 1 To 2) As Long, d() As Long, n As Long
    On Error Resume Next
    n = a(6)
    Console.WriteLine "a(6): " & Err.Number: Err.Clear
    n = a(-1)
    Console.WriteLine "a(-1): " & Err.Number: Err.Clear
    a(6) = 1
    Console.WriteLine "a(6) = 1: " & Err.Number: Err.Clear
    n = b(3, 1)
    Console.WriteLine "b(3, 1): " & Err.Number: Err.Clear
    n = b(1, 0)
    Console.WriteLine "b(1, 0): " & Err.Number: Err.Clear
    n = d(0)
    Console.WriteLine "no array yet: " & Err.Number: Err.Clear
    n = LBound(d)
    Console.WriteLine "LBound of none: " & Err.Number: Err.Clear
    n = UBound(a, 2)
    Console.WriteLine "UBound(a, 2): " & Err.Number: Err.Clear
    ReDim d(1, 1)
    n = d(1)
    Console.WriteLine "one index for two dimensions: " & Err.Number: Err.Clear
    ReDim d(5 To 3)
    Console.WriteLine "ReDim d(5 To 3): " & Err.Number: Err.Clear
    n = UBound(d)
    Console.WriteLine "a failed ReDim leaves no array: " & Err.Number: Err.Clear
    ReDim d(4611686018427387904^)
    Console.WriteLine "more elements than memory can have: " & Err.Number: Err.Clear
    ReDim d(3000000000^ To 3000000002^)
    d(3000000001^) = 8
    Console.WriteLine "bounds beyond Long: " & LBound(d) & " to " & UBound(d) & ", " & d(3000000001^) & ", error " & Err.Number
End Sub

Sub Twice(x As Long)
    x = x * 2
End Sub

Sub RedimPinned(x As Long)
    ReDim Pinned(10)
    Console.WriteLine "not reached"
End Sub

Sub Rename(s As String)
    s = s & "+renamed"
End Sub

Sub TestByRef()
    Dim a(3) As Long, s(1) As String
    a(2) = 21
    Twice a(2)
    Console.WriteLine "ByRef element: " & a(2)
    s(1) = "name"
    Rename s(1)
    Console.WriteLine "ByRef String element: " & s(1)
    ' the array of an element passed ByRef is locked: the callee cannot ReDim it away
    ReDim Pinned(2)
    Pinned(1) = 5
    On Error Resume Next
    RedimPinned Pinned(1)
    Console.WriteLine "ReDim while an element is passed: error " & Err.Number & ", still " & UBound(Pinned) & " " & Pinned(1)
    Err.Clear
    ' unlocked after the statement
    ReDim Pinned(7)
    Console.WriteLine "after the call: " & UBound(Pinned) & " error " & Err.Number
    ' atomics on elements
    Dim c(1) As Long
    Console.WriteLine "AtomicAdd on an element: " & AtomicAdd(c(1), 5) & " " & AtomicAdd(c(1), 5) & " " & c(1)
End Sub

Function SumOf(v() As Long) As Long
    Dim i As Long, t As Long
    For i = LBound(v) To UBound(v)
        t = t + v(i)
    Next
    SumOf = t
End Function

Sub GrowBy(v() As Long, ByVal n As Long)
    ReDim Preserve v(LBound(v) To UBound(v) + n)
End Sub

Sub TestParams()
    Dim f(4) As Long, d() As Long, i As Long
    For i = 0 To 4
        f(i) = i
    Next
    ReDim d(1 To 3)
    d(1) = 100: d(2) = 200: d(3) = 300
    Console.WriteLine "sums " & SumOf(f) & " " & SumOf(d)
    GrowBy d, 2
    d(5) = 500
    Console.WriteLine "grown by the callee: " & LBound(d) & " to " & UBound(d) & " sum " & SumOf(d)
    On Error Resume Next
    GrowBy f, 1
    Console.WriteLine "ReDim of a fixed array through a parameter: error " & Err.Number & ", still " & UBound(f)
    Err.Clear
End Sub

Function Words(ByVal n As Long) As String()
    Dim r() As String, i As Long
    ReDim r(n - 1)
    For i = 0 To n - 1
        r(i) = "w" & i
    Next
    Words = r
End Function

Function Squares(ByVal n As Long) As Long()
    ReDim Squares(1 To n)
    Dim i As Long, t() As Long
    ReDim t(1 To n)
    For i = 1 To n
        t(i) = i * i
    Next
    Squares = t
End Function

Sub TestResults()
    Dim w() As String
    w = Words(3)
    Console.WriteLine "result " & UBound(w) & ": " & w(0) & w(1) & w(2)
    Console.WriteLine "UBound(Words(5)) = " & UBound(Words(5)) & ", Words(4)(3) = " & Words(4)(3)
    Console.WriteLine "sum of squares " & SumOf(Squares(4)) & ", Squares(3)(3) = " & Squares(3)(3)
End Sub

Sub TestCopy()
    Dim a() As String, b() As String, f(2) As String
    ReDim a(1)
    a(0) = "x": a(1) = "y"
    b = a
    b(0) = "changed"
    Console.WriteLine "copy: a(0)=" & a(0) & " b(0)=" & b(0) & " b(1)=" & b(1)
    f(1) = "fixed"
    b = f
    Console.WriteLine "from a fixed array: " & UBound(b) & " [" & b(1) & "]"
    b = Words(2)
    Console.WriteLine "from a result: " & UBound(b) & " " & b(1)
    b = b
    Console.WriteLine "b = b: " & UBound(b) & " " & b(1)
End Sub

Sub TestObjects()
    Dim items(2) As ArrItem, i As Long
    For i = 0 To 2
        Set items(i) = New ArrItem
        items(i).Name = "o" & i
    Next
    items(1).Show
    Set items(1).Child = items(2)
    Console.WriteLine "child " & items(1).Child.Name
    Set items(2) = Nothing
    Console.WriteLine "items(2) is Nothing: " & (items(2) Is Nothing) & ", child still " & items(1).Child.Name
    Dim d() As ArrItem
    ReDim d(1)
    Set d(0) = items(0)
    Set d(1) = New ArrItem
    d(1).Name = "d1"
    Console.WriteLine "ReDim of objects"
    ReDim d(0)
    Console.WriteLine "Erase of objects"
    Erase items
    Dim auto(1) As New ArrItem
    auto(1).Name = "auto1"
    Console.WriteLine "As New element: " & auto(1).Name & ", the other made on use: [" & auto(0).Name & "]"
    auto(0).Name = "auto0"
    ReDim made(1) As New ArrItem
    made(0).Name = "made0"
    Console.WriteLine "ReDim As New: " & made(0).Name & ", Is Nothing: " & (made(1) Is Nothing)
    AutoShared(0).Name = "shared0"
    Console.WriteLine "module As New: " & AutoShared(0).Name
    Console.WriteLine "end of TestObjects"
End Sub

Sub TestFields()
    Dim h As ArrHolder
    Set h = New ArrHolder
    h.Fill "f"
    Console.WriteLine "fields: " & h.Text()
    Set h = Nothing
    Console.WriteLine "holder gone"
End Sub

Sub Counter(ByVal Id As Long, v() As Long)
    Dim i As Long, k As Long, n As Long
    For i = 1 To 1000
        For k = 0 To 3
            n = AtomicAdd(Shared(k), 1)
        Next
    Next
    v(0) = Id
    If AtomicAdd(Done, 1) = 4 Then
        Console.WriteLine "threads counted " & Shared(0) & " " & Shared(1) & " " & Shared(2) & " " & Shared(3)
    End If
End Sub

Sub TestThreads()
    Dim mine(2) As Long, t As Long
    mine(1) = 77
    For t = 1 To 4
        CallNew Counter(t, mine)
    Next
    Console.WriteLine "own copy kept: " & mine(0) & " " & mine(1)
End Sub

Sub TestLeak()
    ' every kind of array made and dropped many times; memory must stay flat (seen from outside)
    Dim i As Long, s() As String, o() As ArrItem, f(3) As String, h As ArrHolder
    Quiet = True
    For i = 1 To 20000
        ReDim s(3)
        s(1) = "x" & i
        ReDim Preserve s(5)
        s = Words(4)
        ReDim o(1)
        Set o(0) = New ArrItem
        f(2) = "y" & i
        Set h = New ArrHolder
        h.Fill "z"
    Next
    Erase o
    Set h = Nothing
    Console.WriteLine "leak loop done, items gone " & ItemsGone
End Sub
