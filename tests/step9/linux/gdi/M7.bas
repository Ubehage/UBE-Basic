Attribute VB_Name = "M7"
Option Explicit
' the paths of shapes in an advanced context, in sixteenths of a pixel: M7 kind(3 ellipse, 4 round, 5 box, 0 1 2 arcs) shown null
Private Declare PtrSafe Function BeginPath Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function EndPath Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function FlattenPath Lib "gdi32" (ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function GetPath Lib "gdi32" (ByVal dc As LongPtr, ByVal p As LongPtr, ByVal t As LongPtr, ByVal n As Long) As Long
Private mSeed As LongLong
Private Function R(ByVal N As Long) As Long
    mSeed = (mSeed * 1103515245 + 12345) And 2147483647
    R = (mSeed \ 65536) Mod N
End Function
Sub Main()
    Dim dc As LongLong, m(0 To 5) As Single, md(0 To 5) As Double, u(0 To 5) As Single, i As Long, k As Long, q(0 To 3999) As Long, g(0 To 5999) As Long, t(0 To 1999) As Byte, v(0 To 7) As Long, kind As Long, n As Long, c As Long
    Dim a() As String, s As String, z As String, bad As Long, shown As Long, pen As LongLong, turn As Boolean, simple As Boolean
    Console.Show
    a = Split(Command & "     ", " "): kind = Val(a(0)): turn = a(2) Like "*t*": simple = a(2) Like "*1*"
    dc = W.CreateCompatibleDC(0): W.SetGraphicsMode dc, 2
    If a(2) Like "*n*" Then W.SelectObject dc, W.GetStockObject(8): pen = Gdi.GetStockObject(8)
    If a(2) Like "*w*" Then W.SelectObject dc, W.CreatePen(6, 5, 0): pen = Gdi.CreatePen(6, 5, 0)
    For k = 1 To 1000
        mSeed = k * 7919 + 17: R 2: R 2
        m(0) = 0.6 + R(30000) / 24321: m(3) = 0.6 + R(30000) / 22345: m(4) = R(30000) / 777 - 15: m(5) = R(30000) / 777 - 15
        If simple Then m(0) = 1: m(3) = 1: m(4) = 0: m(5) = 0
        If turn Then m(1) = R(30000) / 14321 - 1: m(2) = R(30000) / 14321 - 1
        For i = 0 To 5: md(i) = m(i): Next
        For i = 0 To 3: v(i) = R(130) - 8: Next
        If v(2) < v(0) Then i = v(2): v(2) = v(0): v(0) = i
        If v(3) < v(1) Then i = v(3): v(3) = v(1): v(1) = i
        For i = 4 To 7: v(i) = R(130) - 8: Next
        If kind = 4 Then v(4) = v(4) \ 3 + 5: v(5) = v(5) \ 3 + 5
        u(0) = 1: u(3) = 1: W.SetWorldTransform dc, VarPtr(m(0))
        BeginPath dc
        Select Case kind
        Case 3: W.Ellipse dc, v(0), v(1), v(2), v(3)
        Case 4: W.RoundRect dc, v(0), v(1), v(2), v(3), v(4), v(5)
        Case 5: W.Rectangle dc, v(0), v(1), v(2), v(3)
        Case 0: W.Arc dc, v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7)
        Case 1: W.Pie dc, v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7)
        Case 2: W.Chord dc, v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7)
        End Select
        EndPath dc: FlattenPath dc
        u(0) = 1 / 16: u(3) = 1 / 16: W.SetWorldTransform dc, VarPtr(u(0))
        n = GetPath(dc, VarPtr(q(0)), VarPtr(t(0)), 2000)
        c = Gdi.GdiPoints(md, pen, kind, v, g)
        s = "": z = ""
        For i = 0 To n - 1: If i = 0 Then s = q(0) & "," & q(1) Else If q(i * 2) <> q(i * 2 - 2) Or q(i * 2 + 1) <> q(i * 2 - 1) Then s = s & " " & q(i * 2) & "," & q(i * 2 + 1)
        Next
        For i = 0 To c - 1: If i = 0 Then z = g(0) & "," & g(1) Else If g(i * 3) <> g(i * 3 - 3) Or g(i * 3 + 1) <> g(i * 3 - 2) Then z = z & " " & g(i * 3) & "," & g(i * 3 + 1)
        Next
        If s <> z Then
            bad = bad + 1
            If bad <= Val(a(1)) Then
                Console.WriteLine k & ": m " & m(0) & " " & m(1) & " " & m(2) & " " & m(3) & " " & m(4) & " " & m(5) & "  box " & v(0) & " " & v(1) & " " & v(2) & " " & v(3) & " / " & v(4) & " " & v(5) & " " & v(6) & " " & v(7)
                Console.WriteLine "  W " & s: Console.WriteLine "  G " & z
            End If
        End If
    Next
    Console.WriteLine "kind " & kind & " " & a(2) & ": bad " & bad
End Sub
