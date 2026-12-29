Attribute VB_Name = "ListPerf"
' How long the two list boxes take with very many items: milliseconds, Windows' first and ours after it.
Option Explicit
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByVal P As LongPtr) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByVal P As LongPtr) As Long
Private mFrom As LongLong

Private Function Took() As String
    Dim a As LongLong, f As LongLong
    QueryPerformanceCounter VarPtr(a): QueryPerformanceFrequency VarPtr(f)
    Took = Format$((a - mFrom) * 1000# / f, "0.0")
    QueryPerformanceCounter VarPtr(mFrom)
End Function

Private Function Make(ByVal K As Long, ByVal Style As Long) As LongLong
    Dim name As String
    name = IIf(K = 0, "LISTBOX", "UBE.ListBox")
    Make = Win32.CreateWindowExW(512, StrPtr(name), 0, &H50200040 Or Style, 10, 10, 200, 200, LbHost, 5, SysInstance(), 0)
    Win32.SendMessageW Make, 48, BenchFont, 0
End Function

Private Sub Fill(ByVal H As LongLong, ByVal N As Long)
    Dim i As Long, s As String, x As LongLong
    x = 12345
    For i = 1 To N
        x = (x * 1103515245 + 12345) And &H7FFFFFFF
        s = "item " & Hex$(x)
        Win32.SendMessageW H, &H180, 0, StrPtr(s)
    Next
End Sub

Public Sub LbPerf(ByVal N As Long, ByVal Sorted As Long)
    Dim k As Long, h As LongLong, i As Long, s As String, t As String, c As Long
    For k = 0 To 1
        t = IIf(k = 0, "Windows ", "ours    ")
        h = Make(k, 0): Took
        Win32.SendMessageW h, 11, 0, 0
        Fill h, N: t = t & " add " & Took()
        Win32.SendMessageW h, 11, 1, 0: Win32.UpdateWindow h: t = t & " show " & Took()
        c = Win32.SendMessageW(h, &H18B, 0, 0)
        s = "zz": For i = 1 To 5: Win32.SendMessageW h, &H18F, -1, StrPtr(s): Next: t = t & " find5 " & Took()
        For i = 1 To 1000: Win32.SendMessageW h, &H197, CLng(CLngLng(i) * 7919 * 13 Mod N), 0: Win32.UpdateWindow h: Next: t = t & " scroll1000 " & Took()
        For i = 1 To 1000: Win32.SendMessageW h, &H181, N \ 2, StrPtr(s): Next: t = t & " insert1000 " & Took()
        For i = 1 To 1000: Win32.SendMessageW h, &H182, N \ 2, 0: Next: t = t & " delete1000 " & Took()
        Win32.SendMessageW h, &H186, N - 1, 0: Win32.UpdateWindow h: t = t & " last " & Took()
        t = t & " sel" & Win32.SendMessageW(h, &H188, 0, 0) & " top" & Win32.SendMessageW(h, &H18E, 0, 0)
        Win32.SendMessageW h, &H184, 0, 0: t = t & " reset " & Took() & " count" & c
        Win32.DestroyWindow h
        Say t
        t = IIf(k = 0, "Windows ", "ours    ")
        h = Make(k, 2): Took
        Win32.SendMessageW h, 11, 0, 0
        Fill h, Sorted: t = t & " sorted add of " & Sorted & ": " & Took()
        s = "item 7": Win32.SendMessageW h, &H18F, -1, StrPtr(s): t = t & " find " & Took()
        Win32.DestroyWindow h
        t = t & " destroy " & Took()
        h = Make(k, 8): Win32.SendMessageW h, 11, 0, 0: Fill h, N: Win32.SendMessageW h, 11, 1, 0: Took
        Win32.SendMessageW h, &H185, 1, -1: Win32.UpdateWindow h: t = t & " choose all " & Took()
        c = Win32.SendMessageW(h, &H190, 0, 0): t = t & " count " & c & " " & Took()
        Win32.DestroyWindow h
        Say t
    Next
End Sub

' Many items: the same random changes in Windows' list and ours, and now and then every item is compared.
Public Sub LbBig(ByVal Seeds As Long, ByVal Steps As Long)
    Dim h(0 To 1) As LongLong, a(0 To 1) As LongLong, k As Long, i As Long, j As Long, s As String, m As Long, w As LongLong, bad As Long, one As Long, looks As Long, most As Long
    For one = 1 To Seeds
        Seed one
        For k = 0 To 1: h(k) = Make(k, Pick(0, 2, 8, &H800, &H802)): Seed one: Next
        For i = 1 To Steps
            j = Rand(100): w = 0: s = RandText() & Rand(500)
            m = Win32.SendMessageW(h(0), &H18B, 0, 0)
            If m > most Then most = m
            If j < 55 Then
                For k = 0 To 1: a(k) = Win32.SendMessageW(h(k), &H180, 0, StrPtr(s)): Next
                For k = 0 To 1: Win32.SendMessageW h(k), &H19A, a(k), i * 4294967299^: Next
            ElseIf j < 70 Then
                w = Rand(m + 1)
                For k = 0 To 1: a(k) = Win32.SendMessageW(h(k), &H181, w, StrPtr(s)): Next
            ElseIf j < 94 - IIf(i > Steps \ 2, 0, 15) Then
                w = Rand(m + 1)
                For k = 0 To 1: a(k) = Win32.SendMessageW(h(k), &H182, w, 0): Next
            ElseIf j < 96 Then
                w = Rand(m + 1)
                For k = 0 To 1: a(k) = Win32.SendMessageW(h(k), &H18F, w, StrPtr(s)): Next
            Else
                w = Rand(m + 1)
                For k = 0 To 1: Win32.SendMessageW h(k), &H186, w, 0: Win32.SendMessageW h(k), &H185, 1, w: a(k) = Win32.SendMessageW(h(k), &H18E, 0, 0): Next
            End If
            If a(0) <> a(1) Then bad = bad + 1: Say "seed " & one & " step " & i & " kind " & j & ": " & a(0) & ", ours " & a(1): Exit For
            If i Mod 2000 = 0 Then If Not SameItems(h(0), h(1)) Then bad = bad + 1: Say "seed " & one & " step " & i & ": items differ": Exit For Else looks = looks + 1
        Next
        For k = 0 To 1: Win32.DestroyWindow h(k): Next
    Next
    Say Seeds & " lists of up to " & most & " items, " & looks & " times all items the same, " & bad & " failed"
End Sub

Private Function SameItems(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim i As Long, x(0 To 199) As Integer, y(0 To 199) As Integer, n As Long
    n = Win32.SendMessageW(A, &H18B, 0, 0)
    If n <> Win32.SendMessageW(B, &H18B, 0, 0) Then Exit Function
    For i = 0 To n - 1
        If Win32.SendMessageW(A, &H189, i, VarPtr(x(0))) <> Win32.SendMessageW(B, &H189, i, VarPtr(y(0))) Then Exit Function
        If StrComp(TextIn(x), TextIn(y), vbBinaryCompare) <> 0 Then Exit Function
        If Win32.SendMessageW(A, &H199, i, 0) <> Win32.SendMessageW(B, &H199, i, 0) Then Exit Function
        If Win32.SendMessageW(A, &H187, i, 0) <> Win32.SendMessageW(B, &H187, i, 0) Then Exit Function
    Next
    SameItems = True
End Function

Private Function TextIn(X() As Integer) As String
    Dim i As Long
    Do While X(i) <> 0: TextIn = TextIn & ChrW$(X(i)): i = i + 1: Loop
End Function
