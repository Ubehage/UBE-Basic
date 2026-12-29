Attribute VB_Name = "H2"
Option Explicit
Private Declare PtrSafe Function K32GetProcessMemoryInfo Lib "kernel32" (ByVal h As LongPtr, ByVal p As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Function Memory() As LongLong
    Dim m(0 To 9) As LongLong, r As Long
    m(0) = 80: r = K32GetProcessMemoryInfo(GetCurrentProcess(), VarPtr(m(0)), 80)
    Memory = m(7) \ 1024
End Function
Private Function Gone(ByVal H As LongLong) As Boolean
    Gone = ThingAt(H) Is Nothing
End Function
Sub Main()
    Dim i As Long, k As Long, a() As String, b() As String, bad As Long, h(0 To 7) As LongLong, old(0 To 4999) As LongLong, dc As LongLong, map As LongLong, t As Double, before As LongLong, seen As Long
    Console.Show
    For k = 0 To 3
        a = Split(OldW.Run(k), vbLf): b = Split(OldG.Run(k), vbLf): bad = 0
        For i = 0 To UBound(a)
            If a(i) <> b(i) Then bad = bad + 1: Console.WriteLine k & ": Windows " & a(i) & "  mine " & b(i)
        Next
        Console.WriteLine "handles " & k & ": " & UBound(a) & " calls, different " & bad
    Next
    ' the same place again: old handles stay old, and new ones are none of them
    dc = Gdi.CreateCompatibleDC(0): map = Gdi.CreateBitmap(50, 50, 1, 32, 0): Gdi.SelectObject dc, map: bad = 0
    For k = 0 To 30000
        i = k Mod 5000
        If old(i) <> 0 Then
            If Not Gone(old(i)) Then bad = bad + 1
            If (old(i) And 262143) < 2000 Then seen = seen + 1
        End If
        old(i) = Gdi.CreatePen(0, 1, k)
        If old(i) <= 31 Or old(i) > 2147483647 Then bad = bad + 1
        If Gone(old(i)) Then bad = bad + 1
        If Gdi.DeleteObject(old(i)) <> 1 Then bad = bad + 1
        If Gdi.DeleteObject(old(i)) <> 0 Then bad = bad + 1
    Next
    Console.WriteLine "places used again: wrong " & bad & ", places below 2000: " & seen & " of 25001"
    For k = 1 To 4
        before = Memory(): t = Timer
        For i = 1 To 100000
            h(0) = Gdi.CreatePen(0, 1, i): h(1) = Gdi.CreateSolidBrush(i)
            Gdi.SelectObject dc, h(0): Gdi.SelectObject dc, h(1): Gdi.DeleteObject h(0): Gdi.DeleteObject h(1)
            If i Mod 10 = 0 Then h(2) = Gdi.CreateCompatibleDC(0): h(3) = Gdi.CreateBitmap(20, 20, 1, 32, 0): Gdi.SelectObject h(2), h(3): Gdi.SelectObject h(2), h(1): Gdi.LineTo h(2), 9, 9: Gdi.DeleteDC h(2): Gdi.DeleteObject h(3)
        Next
        Console.WriteLine "100000 rounds: private memory " & before & " -> " & Memory() & " KB, " & Format$(Timer - t, "0.00") & " s"
    Next
    t = Timer
    For i = 1 To 5000000: Gdi.SetPixel dc, i And 31, 3, i: Next
    Console.WriteLine "5 million SetPixel: " & Format$(Timer - t, "0.00") & " s"
    t = Timer
    For i = 1 To 5000000: k = k Xor Gdi.GetPixel(dc, i And 31, 3): Next
    Console.WriteLine "5 million GetPixel: " & Format$(Timer - t, "0.00") & " s"
End Sub
