Attribute VB_Name = "CollMix"
' A Collection against a plain list: random Adds, Removes and reads of every kind must agree; then threads that read one
' Collection together, and objects that use the Collection while they end.
Option Explicit

Private mBad As Long
Private mShared As Collection
Private mSum(0 To 7) As LongLong

Private Sub Bad(ByVal What As String)
    mBad = mBad + 1
    If mBad < 20 Then Console.WriteLine "WRONG: " & What
End Sub

Private Sub Check(ByVal C As Collection, L() As Long, K() As Boolean, ByVal N As Long)
    Dim i As Long, V As Variant
    If C.Count <> N Then Bad "Count " & C.Count & " for " & N
    For i = 1 To N
        If C(i) <> L(i) Then Bad "item " & i: Exit For
        If K(i) Then
            If C("k" & L(i)) <> L(i) Then Bad "key of " & i
        End If
    Next
    i = 0
    For Each V In C
        i = i + 1
        If V <> L(i) Then Bad "For Each " & i: Exit For
    Next
    If i <> N Then Bad "For Each gave " & i & " of " & N
End Sub

Private Sub Mix(ByVal Steps As Long, ByVal Grow As Single)
    Dim c As New Collection, L() As Long, K() As Boolean, n As Long, s As Long, p As Long, i As Long, made As Long, hasKey As Boolean
    Dim r As Single, V As Variant, late As Long
    ReDim L(0 To Steps + 1): ReDim K(0 To Steps + 1)
    For s = 1 To Steps
        If Rnd < Grow Or n = 0 Then
            made = made + 1
            hasKey = Rnd < 0.5
            r = Rnd
            If n = 0 Or r < 0.4 Then
                p = n + 1
                If hasKey Then c.Add made, "K" & made Else c.Add made
            ElseIf r < 0.7 Then
                p = Int(Rnd * n) + 1
                If K(p) And Rnd < 0.5 Then V = "k" & L(p) Else V = p
                If hasKey Then c.Add made, "k" & made, V Else c.Add made, , V
            Else
                p = Int(Rnd * n) + 1
                If K(p) And Rnd < 0.5 Then V = "k" & L(p) Else V = p
                If hasKey Then c.Add made, "k" & made, , V Else c.Add made, , , V
                p = p + 1
            End If
            For i = n To p Step -1: L(i + 1) = L(i): K(i + 1) = K(i): Next
            L(p) = made: K(p) = hasKey: n = n + 1
        Else
            p = Int(Rnd * n) + 1
            If Rnd < 0.2 Then p = 1
            If K(p) And Rnd < 0.5 Then c.Remove "k" & L(p) Else c.Remove p
            For i = p To n - 1: L(i) = L(i + 1): K(i) = K(i + 1): Next
            n = n - 1
        End If
        If s Mod (Steps \ 20) = 0 Then Check c, L, K, n
    Next
    ' everything goes, from inside a loop
    late = 0
    For Each V In c
        late = late + 1
        c.Remove 1
    Next
    If late <> n Or c.Count <> 0 Then Bad "emptying in a loop: " & late & " of " & n
    c.Add 1, "k1"
    If c("K1") <> 1 Then Bad "after emptying"
End Sub

Private Sub Reader(ByVal Which As Long)
    Dim i As Long, V As Variant, sum As LongLong, j As Long
    For j = 1 To 20
        For Each V In mShared: sum = sum + V: Next
        For i = 1 To mShared.Count: sum = sum + mShared(i): Next
        For i = 1 To mShared.Count: sum = sum + mShared("key " & i): Next
    Next
    mSum(Which) = sum
End Sub

Private Sub Threads()
    Dim i As Long, t(0 To 7) As Thread, n As LongLong
    Set mShared = New Collection
    n = 20000
    For i = 1 To n: mShared.Add i, "Key " & i: Next
    For i = 0 To 7: Set t(i) = CallNew Reader(i): Next
    For i = 0 To 7: t(i).Wait: Next
    For i = 0 To 7
        If mSum(i) <> 60 * (n * (n + 1) \ 2) Then Bad "thread " & i & ": " & mSum(i)
    Next
    Set mShared = Nothing
End Sub

Public Sub Main(): Console.Show
    Dim i As Long
    Rnd -7: Randomize 3
    For i = 1 To 30
        Mix 40 * i, 0.5
        Mix 200 * i, 0.7
    Next
    Mix 20000, 0.8
    Mix 20000, 0.55
    Console.WriteLine "mixed: " & mBad & " wrong"
    Threads
    Console.WriteLine "threads: " & mBad & " wrong"
End Sub
