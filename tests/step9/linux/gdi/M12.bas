Attribute VB_Name = "M12"
Option Explicit
' broken metafiles must not harm: bytes changed and ends cut off at random
Sub Main()
    Dim k As Long, i As Long, j As Long, f As Integer, b() As Byte, c() As Byte, h As LongLong, dc As LongLong, box(0 To 3) As Long, n As Long, e As Boolean, t As Double, m As Long, s As Long
    Console.Show
    dc = Gdi.CreateCompatibleDC(0): Gdi.SelectObject dc, Gdi.CreateBitmap(160, 120, 1, 32, 0): box(2) = 100: box(3) = 90
    Rnd -1: Randomize 5
    For k = 1 To 5
        e = k <= 3: f = FreeFile: Open Choose(k, "f1.emf", "f2.emf", "f3.emf", "f4.wmf", "f5.wmf") For Binary As #f: ReDim b(0 To LOF(f) - 1): Get #f, , b: Close #f
        t = Timer: m = 0
        For i = 1 To 6000
            c = b: n = UBound(b) + 1
            For j = 1 To 1 + Rnd * 4
                s = Int(Rnd * n)
                If Rnd < 0.6 And n > 400 Then s = Int(Rnd * 400)
                c(s) = Choose(1 + Int(Rnd * 4), 255, 0, Int(Rnd * 256), 127)
            Next
            If Rnd < 0.2 Then n = Int(Rnd * n)
            ReDim Preserve c(0 To n)
            If Command = "s" Then
                f = FreeFile: Open "bad.bin" For Output As #f: Close #f: Open "bad.bin" For Binary As #f: Put #f, , c: Close #f
            End If
            If e Then
                h = Gdi.SetEnhMetaFileBits(n, VarPtr(c(0))): If h <> 0 Then m = m + 1: Gdi.PlayEnhMetaFile dc, h, VarPtr(box(0)): Gdi.DeleteEnhMetaFile h
            Else
                h = Gdi.SetMetaFileBitsEx(n, VarPtr(c(0))): If h <> 0 Then m = m + 1: Gdi.SaveDC dc: Gdi.PlayMetaFile dc, h: Gdi.RestoreDC dc, -1: Gdi.DeleteMetaFile h
            End If
        Next
        Console.WriteLine k & ": played " & m & " in " & Format$(Timer - t, "0.0") & " s"
    Next
End Sub
