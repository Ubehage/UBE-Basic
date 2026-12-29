Attribute VB_Name = "GdiRegions"
' Areas made of rectangles: RECTs in bands, sorted from the top down and in a band from left to right. Rectangles of a band have the same top
' and bottom, bands do not overlap, and rectangles in a band do not touch. Clipping and CombineRgn use them.
Option Explicit

Public Type GdiRects
    At As LongLong
    Count As Long
    Room As Long
End Type

Public Sub RectsFree(R As GdiRects)
    If R.At <> 0 Then MemFree R.At
    R.At = 0: R.Count = 0: R.Room = 0
End Sub

Public Sub RectsAdd(R As GdiRects, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim a As LongLong
    If R.Count = R.Room Then
        R.Room = R.Room * 2 + 4
        a = MemAlloc(R.Room * 16^)
        If R.At <> 0 Then
            MemCopy a, R.At, R.Count * 16^
            MemFree R.At
        End If
        R.At = a
    End If
    a = R.At + R.Count * 16^
    MemLong(a) = X1: MemLong(a + 4) = Y1: MemLong(a + 8) = X2: MemLong(a + 12) = Y2
    R.Count = R.Count + 1
End Sub

Public Sub RectsOne(R As GdiRects, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    R.Count = 0
    If X1 < X2 And Y1 < Y2 Then RectsAdd R, X1, Y1, X2, Y2
End Sub

Public Sub RectsCopy(R As GdiRects, ByVal At As LongLong, ByVal Count As Long)
    Dim i As Long
    R.Count = 0
    For i = 0 To Count - 1
        RectsAdd R, MemLong(At + i * 16^), MemLong(At + i * 16^ + 4), MemLong(At + i * 16^ + 8), MemLong(At + i * 16^ + 12)
    Next
End Sub

Public Sub RectsMove(R As GdiRects, ByVal X As Long, ByVal Y As Long)
    Dim a As LongLong
    If X = 0 And Y = 0 Then Exit Sub
    For a = R.At To R.At + (R.Count - 1) * 16^ Step 16
        MemLong(a) = MemLong(a) + X: MemLong(a + 4) = MemLong(a + 4) + Y
        MemLong(a + 8) = MemLong(a + 8) + X: MemLong(a + 12) = MemLong(a + 12) + Y
    Next
End Sub

' The end of the band that starts at P (Ends: of all bands).
Private Function BandEnd(ByVal P As LongLong, ByVal Ends As LongLong) As LongLong
    Dim top As Long
    top = MemLong(P + 4)
    Do
        P = P + 16
        If P >= Ends Then Exit Do
    Loop While MemLong(P + 4) = top
    BandEnd = P
End Function

' R gets what is in A and B (Mode 1, RGN_AND), in one of them (2), in only one (3), or in A but not in B (4). R is another one than A and B.
Public Sub RectsCombine(R As GdiRects, A As GdiRects, B As GdiRects, ByVal Mode As Long)
    Dim pa As LongLong, pb As LongLong, ea As LongLong, eb As LongLong, na As LongLong, nb As LongLong, y As Long, nxt As Long, last As Long, now As Long
    Dim ia As LongLong, ib As LongLong, first As LongLong, second As LongLong
    R.Count = 0
    pa = A.At: ea = pa + A.Count * 16^: pb = B.At: eb = pb + B.Count * 16^
    y = -2147483647: last = -1
    If pa < ea Then na = BandEnd(pa, ea)
    If pb < eb Then nb = BandEnd(pb, eb)
    Do While pa < ea Or pb < eb
        ' from y to nxt nothing changes from line to line; ia and ib are the bands there, 0 for none
        nxt = 2147483647: ia = 0: ib = 0
        If pa < ea Then
            If MemLong(pa + 4) > y Then nxt = MemLong(pa + 4) Else ia = pa: nxt = MemLong(pa + 12)
        End If
        If pb < eb Then
            If MemLong(pb + 4) > y Then
                If MemLong(pb + 4) < nxt Then nxt = MemLong(pb + 4)
            Else
                ib = pb
                If MemLong(pb + 12) < nxt Then nxt = MemLong(pb + 12)
            End If
        End If
        If ia <> 0 Or ib <> 0 Then
            now = R.Count
            MixBands R, ia, na, ib, nb, Mode, y, nxt
            If R.Count > now Then
                If last >= 0 Then If SameBand(R, last, now) Then R.Count = now
                If R.Count > now Then last = now
            End If
        End If
        y = nxt
        If pa < ea Then
            If MemLong(pa + 12) <= y Then
                pa = na
                If pa < ea Then na = BandEnd(pa, ea)
            End If
        End If
        If pb < eb Then
            If MemLong(pb + 12) <= y Then
                pb = nb
                If pb < eb Then nb = BandEnd(pb, eb)
            End If
        End If
        If Mode = 1 And (pa >= ea Or pb >= eb) Then Exit Do
    Loop
End Sub

' The rectangles of two bands put together, for the lines from Y1 to Y2.
Private Sub MixBands(R As GdiRects, ByVal A As LongLong, ByVal EndA As LongLong, ByVal B As LongLong, ByVal EndB As LongLong, ByVal Mode As Long, _
    ByVal Y1 As Long, ByVal Y2 As Long)
    Dim inA As Boolean, inB As Boolean, x As Long, xa As Long, xb As Long, start As Long, yes As Boolean, was As Boolean
    If A = 0 Then EndA = 0
    If B = 0 Then EndB = 0
    Do While A < EndA Or B < EndB
        xa = 2147483647: xb = 2147483647
        If A < EndA Then xa = MemLong(A + IIf(inA, 8, 0))
        If B < EndB Then xb = MemLong(B + IIf(inB, 8, 0))
        x = IIf(xa < xb, xa, xb)
        If xa = x Then
            If inA Then A = A + 16
            inA = Not inA
        End If
        If xb = x Then
            If inB Then B = B + 16
            inB = Not inB
        End If
        Select Case Mode
        Case 1: yes = inA And inB
        Case 2: yes = inA Or inB
        Case 3: yes = inA <> inB
        Case Else: yes = inA And Not inB
        End Select
        If yes And Not was Then
            start = x
        ElseIf was And Not yes Then
            RectsAdd R, start, Y1, x, Y2
        End If
        was = yes
    Loop
End Sub

' The band from Now on has the same rectangles as the one from Last on that ends where it starts: that one takes its lines.
Private Function SameBand(R As GdiRects, ByVal Last As Long, ByVal Now As Long) As Boolean
    Dim i As Long, a As LongLong, b As LongLong, n As Long
    n = Now - Last
    If R.Count - Now <> n Then Exit Function
    a = R.At + Last * 16^: b = R.At + Now * 16^
    If MemLong(a + 12) <> MemLong(b + 4) Then Exit Function
    For i = 0 To n - 1
        If MemLong(a + i * 16) <> MemLong(b + i * 16) Or MemLong(a + i * 16 + 8) <> MemLong(b + i * 16 + 8) Then Exit Function
    Next
    For i = 0 To n - 1: MemLong(a + i * 16 + 12) = MemLong(b + 12): Next
    SameBand = True
End Function

' NULLREGION 1, SIMPLEREGION 2, COMPLEXREGION 3.
Public Function RectsKind(R As GdiRects) As Long
    RectsKind = IIf(R.Count > 1, 3, R.Count + 1)
End Function
