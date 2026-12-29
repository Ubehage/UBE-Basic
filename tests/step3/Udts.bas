Attribute VB_Name = "Udts"
Option Explicit
' User-defined types: layout, members, nested Types, fixed and dynamic array members, arrays of Types,
' assignment (deep copies), Function results, ByRef, class fields, objects inside, errors 9 and 10,
' CallNew, and memory that stays flat.

Public Type Inner
    Tag As String
    N As Integer
End Type

Public Type Mixed
    B As Byte
    L As Long
    I As Integer
    LL As LongLong
    S As String
    Flag As Boolean
    Sub1 As Inner
    Fix(1 To 3) As Long
    Names(2) As String
    Dyn() As String
    O As UdtObj
End Type

Public Type Point
    X As Long
    Y As Long
End Type

Public Type Grid
    Cells(1 To 2, 1 To 3) As Integer
End Type

' What a thread is given (CallNew refuses Types that hold objects).
Public Type Job
    S As String
    Sub1 As Inner
    Dyn() As String
    L As Long
End Type

Public Type Huge
    Data(1 To 200000) As Long
    S As String
End Type

Public ObjsGone As Long
Public Quiet As Boolean
Public Shared As Mixed
Private ThreadsDone As Long

Sub Main(): Console.Show
    TestLayout
    TestMembers
    TestCopy
    TestArrays
    TestResults
    TestByRef
    TestObjects
    TestFields
    TestErrors
    UdtOther.TestOther
    TestThreads
    TestBigFrames 1
    TestLeak
End Sub

Sub TestLayout()
    Dim m As Mixed, p As Point, g As Grid
    Console.WriteLine "offsets: " & (VarPtr(m.L) - VarPtr(m)) & " " & (VarPtr(m.I) - VarPtr(m)) & " " & _
        (VarPtr(m.LL) - VarPtr(m)) & " " & (VarPtr(m.S) - VarPtr(m)) & " " & (VarPtr(m.Flag) - VarPtr(m)) & " " & _
        (VarPtr(m.Sub1) - VarPtr(m)) & " " & (VarPtr(m.Sub1.N) - VarPtr(m)) & " " & (VarPtr(m.Fix(1)) - VarPtr(m)) & " " & _
        (VarPtr(m.Fix(3)) - VarPtr(m)) & " " & (VarPtr(m.Names(0)) - VarPtr(m)) & " " & (VarPtr(m.Dyn) - VarPtr(m)) & " " & _
        (VarPtr(m.O) - VarPtr(m))
    Console.WriteLine "point: " & (VarPtr(p.Y) - VarPtr(p)) & ", grid cell (2,1) at " & (VarPtr(g.Cells(2, 1)) - VarPtr(g)) & _
        ", (1,2) at " & (VarPtr(g.Cells(1, 2)) - VarPtr(g))
    Console.WriteLine "zeroed: " & m.B & " " & m.L & " [" & m.S & "] " & m.Flag & " " & m.Sub1.N & " [" & m.Names(2) & "] " & (m.O Is Nothing)
End Sub

Sub TestMembers()
    Dim m As Mixed, k As Long
    m.B = 200
    m.L = -5
    m.I = 300
    m.LL = 9000000000^
    m.S = "hello"
    m.Flag = True
    m.Sub1.Tag = "inner"
    m.Sub1.N = m.I + 1
    For k = 1 To 3
        m.Fix(k) = k * 10
    Next
    m.Names(0) = "a": m.Names(2) = "c"
    ReDim m.Dyn(1 To 2)
    m.Dyn(2) = "dyn"
    Console.WriteLine "members: " & m.B & " " & m.L & " " & m.I & " " & m.LL & " " & m.S & " " & m.Flag & " " & _
        m.Sub1.Tag & " " & m.Sub1.N & " " & m.Fix(1) + m.Fix(2) + m.Fix(3) & " " & m.Names(0) & m.Names(1) & m.Names(2) & _
        " " & LBound(m.Dyn) & "-" & UBound(m.Dyn) & " " & m.Dyn(2)
    m.S = m.S & " world"
    m.Sub1.Tag = m.Sub1.Tag & m.S
    Console.WriteLine "strings: " & m.S & " / " & m.Sub1.Tag
    ReDim Preserve m.Dyn(1 To 3)
    m.Dyn(3) = "more"
    Console.WriteLine "preserved: " & m.Dyn(2) & " " & m.Dyn(3) & " " & UBound(m.Fix) & " " & LBound(m.Names)
    Erase m.Fix
    Erase m.Names
    Console.WriteLine "fixed members erased: " & m.Fix(2) & " [" & m.Names(0) & "]"
    Erase m.Dyn
    On Error Resume Next
    k = UBound(m.Dyn)
    Console.WriteLine "dynamic member erased: error " & Err.Number
    Err.Clear
    k = m.Fix(4)
    Console.WriteLine "m.Fix(4): error " & Err.Number
    Err.Clear
    Shared.L = 41
    Shared.L = Shared.L + 1
    Shared.Sub1.Tag = "shared"
    Console.WriteLine "module variable: " & Shared.L & " " & Shared.Sub1.Tag
End Sub

Sub TestCopy()
    Dim a As Mixed, b As Mixed
    a.S = "first"
    a.Sub1.Tag = "tag"
    a.Fix(2) = 22
    a.Names(1) = "n1"
    ReDim a.Dyn(1)
    a.Dyn(0) = "d0"
    b = a
    b.S = "second"
    b.Sub1.Tag = "other"
    b.Names(1) = "n2"
    b.Dyn(0) = "e0"
    b.Fix(2) = 33
    Console.WriteLine "deep copy: " & a.S & " " & a.Sub1.Tag & " " & a.Fix(2) & " " & a.Names(1) & " " & a.Dyn(0) & _
        " | " & b.S & " " & b.Sub1.Tag & " " & b.Fix(2) & " " & b.Names(1) & " " & b.Dyn(0)
    a = a
    Console.WriteLine "self: " & a.S & " " & a.Dyn(0)
    b.Sub1 = a.Sub1
    Console.WriteLine "member Type copied: " & b.Sub1.Tag
    Dim p As Point, q As Point
    p.X = 1: p.Y = 2
    q = p
    q.X = 9
    Console.WriteLine "plain copy: " & p.X & p.Y & " " & q.X & q.Y
End Sub

Sub TestArrays()
    Dim pts(1 To 3) As Point, ms() As Mixed, k As Long, g(1) As Grid
    For k = 1 To 3
        pts(k).X = k
        pts(k).Y = k * k
    Next
    Console.WriteLine "fixed array of Types: " & pts(1).Y & " " & pts(2).Y & " " & pts(3).Y
    ReDim ms(2)
    ms(0).S = "zero"
    ms(1).S = "one"
    ms(1).Sub1.Tag = "t1"
    ReDim ms(1).Dyn(2)
    ms(1).Dyn(2) = "deep"
    ms(2) = ms(1)
    ms(2).Dyn(2) = "deeper"
    ReDim Preserve ms(3)
    ms(3).S = "three"
    Console.WriteLine "dynamic array of Types: " & ms(0).S & " " & ms(1).S & " " & ms(1).Dyn(2) & " " & ms(2).Dyn(2) & _
        " " & ms(2).Sub1.Tag & " " & ms(3).S & " " & UBound(ms)
    Dim cp() As Mixed
    cp = ms
    cp(1).Dyn(2) = "changed"
    Console.WriteLine "array copy is deep: " & ms(1).Dyn(2) & " " & cp(1).Dyn(2)
    ReDim Preserve ms(1)
    Console.WriteLine "cut: " & UBound(ms) & " " & ms(1).S
    g(1).Cells(2, 3) = 23
    Console.WriteLine "grid: " & g(1).Cells(2, 3) & " " & g(0).Cells(1, 1)
    Dim fx(1) As Mixed
    fx(0).S = "x": fx(1).Names(2) = "y": fx(1).L = 5
    Erase fx
    Console.WriteLine "fixed array of Types erased: [" & fx(0).S & "] [" & fx(1).Names(2) & "] " & fx(1).L
    On Error Resume Next
    k = pts(4).X
    Console.WriteLine "pts(4): error " & Err.Number
    Err.Clear
End Sub

Function MakePoint(ByVal X As Long, ByVal Y As Long) As Point
    MakePoint.X = X
    MakePoint.Y = Y
End Function

Function MakeMixed(ByVal S As String) As Mixed
    Dim r As Mixed
    r.S = S
    r.Sub1.Tag = S & "!"
    ReDim r.Dyn(0)
    r.Dyn(0) = S & "?"
    r.Names(1) = S & "#"
    MakeMixed = r
End Function

Sub TestResults()
    Dim p As Point, m As Mixed
    p = MakePoint(3, 4)
    Console.WriteLine "result: " & p.X & " " & p.Y & " " & MakePoint(5, 6).Y & " " & MakePoint(7, 8).X + MakePoint(1, 1).Y
    m = MakeMixed("mm")
    Console.WriteLine "Mixed result: " & m.S & " " & m.Sub1.Tag & " " & m.Dyn(0) & " " & m.Names(1)
    Console.WriteLine "members of results: " & MakeMixed("r").Sub1.Tag & " " & MakeMixed("q").Dyn(0) & " " & _
        MakeMixed("z").Names(1) & " " & UBound(MakeMixed("u").Dyn)
    m = MakeMixed(m.S & "x")
    Console.WriteLine "from itself: " & m.S & " " & m.Dyn(0)
End Sub

Sub Bump(p As Point)
    p.X = p.X + 100
End Sub

Sub Rename(s As String)
    s = s & "+"
End Sub

Sub Grow(d() As String)
    ReDim Preserve d(UBound(d) + 1)
    d(UBound(d)) = "grown"
End Sub

Sub TestByRef()
    Dim p As Point, pts(2) As Point, m As Mixed
    Bump p
    Bump pts(1)
    Bump MakePoint(1, 1)
    Console.WriteLine "ByRef Type: " & p.X & " " & pts(1).X & " " & pts(0).X
    m.S = "s"
    m.Sub1.Tag = "t"
    Rename m.S
    Rename m.Sub1.Tag
    m.Names(1) = "n"
    Rename m.Names(1)
    Console.WriteLine "ByRef members: " & m.S & " " & m.Sub1.Tag & " " & m.Names(1)
    ReDim m.Dyn(0)
    Grow m.Dyn
    Console.WriteLine "ByRef array member: " & UBound(m.Dyn) & " " & m.Dyn(1)
    Dim n As Long
    n = AtomicAdd(pts(2).Y, 5)
    n = AtomicAdd(pts(2).Y, 5)
    Console.WriteLine "atomic member: " & n & " " & pts(2).Y
End Sub

Sub TestObjects()
    Dim a As Mixed, b As Mixed, arr() As Mixed
    Set a.O = New UdtObj
    a.O.Name = "one"
    b = a
    Console.WriteLine "shared object: " & (a.O Is b.O) & " " & b.O.Name
    Set a.O = Nothing
    Console.WriteLine "still alive: " & ObjsGone & " " & b.O.Name
    Set b.O = Nothing
    Console.WriteLine "gone: " & ObjsGone
    ReDim arr(1)
    Set arr(1).O = New UdtObj
    arr(1).O.Name = "in array"
    arr(0) = arr(1)
    Set arr(1).O = Nothing
    Console.WriteLine "array keeps it: " & ObjsGone & " " & arr(0).O.Name
    Erase arr
    Console.WriteLine "array erased: " & ObjsGone
    a.Sub1.Tag = "x"
    Set a.O = New UdtObj
    a.O.Name = "replaced"
    a = b
    Console.WriteLine "assigned over: " & ObjsGone & " " & (a.O Is Nothing)
End Sub

Sub TestFields()
    Dim h As UdtHolder
    Set h = New UdtHolder
    h.Fill "field"
    Console.WriteLine "class field: " & h.Describe
    Set h = Nothing
    Console.WriteLine "holder gone: " & ObjsGone
End Sub

Sub HoldDyn(s As String)
    ReDim Shared.Dyn(0)
End Sub

Sub HoldAndAssign(s As String)
    Dim other As Mixed
    Shared = other
End Sub

Sub TestErrors()
    On Error Resume Next
    ReDim Shared.Dyn(1)
    Shared.Dyn(1) = "kept"
    HoldDyn Shared.Dyn(1)
    Console.WriteLine "ReDim while an element is passed: error " & Err.Number & ", " & Shared.Dyn(1)
    Err.Clear
    HoldAndAssign Shared.Dyn(1)
    Console.WriteLine "assignment while an element is passed: error " & Err.Number & ", " & Shared.Dyn(1)
    Err.Clear
End Sub

Function Worker(ByVal Id As Long, m As Job) As Job
    Dim k As Long
    m.S = m.S & Id
    m.Dyn(0) = m.Dyn(0) & Id
    For k = 1 To 1000
        Worker.L = Worker.L + 1
    Next
    Worker.S = "result"
    AtomicAdd ThreadsDone, 1
End Function

Sub TestThreads()
    Dim m As Job, t As Long
    m.S = "mine"
    ReDim m.Dyn(0)
    m.Dyn(0) = "dyn"
    For t = 1 To 3
        CallNew Worker(t, m)
    Next
    Console.WriteLine "own copy kept: " & m.S & " " & m.Dyn(0)
    Do While AtomicAdd(ThreadsDone, 0) < 3
    Loop
    Console.WriteLine "threads done"
End Sub

' A local of 800 KB in each of three calls: every page of a frame is probed, so the stack grows in order.
Sub TestBigFrames(ByVal Depth As Long)
    Dim h As Huge
    h.Data(200000) = Depth
    h.Data(1) = Depth
    h.S = "d" & Depth
    If Depth < 3 Then TestBigFrames Depth + 1
    Console.WriteLine "big frame " & Depth & ": " & h.Data(1) + h.Data(200000) & " " & h.S
End Sub

Sub TestLeak()
    Dim i As Long, a As Mixed, b As Mixed, arr() As Mixed, h As UdtHolder, p As Point
    Quiet = True
    For i = 1 To 20000
        a.S = "x" & i
        a.Sub1.Tag = a.S
        a.Names(i Mod 3) = a.S
        ReDim a.Dyn(2)
        a.Dyn(1) = a.S
        Set a.O = New UdtObj
        b = a
        a = MakeMixed("y")
        ReDim arr(1)
        arr(0) = b
        arr(1) = MakeMixed("z")
        ReDim Preserve arr(2)
        Set h = New UdtHolder
        h.Fill "w"
        p = MakePoint(i, i)
    Next
    Erase arr
    Set h = Nothing
    Console.WriteLine "leak loop done " & p.X & ", objects gone " & ObjsGone
End Sub
