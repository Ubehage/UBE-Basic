Attribute VB_Name = "Many"
Option Explicit
Sub Main()
    Dim i As Long, bad As Long, n As Long, L As ListBox
    Console.Show
    Load F1
    For i = 1 To 5000
        F1.L1.AddItem Format$((i * 7919&) Mod 5003, "00000"): F1.L1.ItemData(F1.L1.NewIndex) = (i * 7919&) Mod 5003
        F1.C1.AddItem Format$((i * 7919&) Mod 5003, "00000")
    Next
    For i = 1000 To 0 Step -7: F1.L1.RemoveItem i: F1.C1.RemoveItem i: Next
    For i = 1 To F1.L1.ListCount - 1
        If F1.L1.List(i) <= F1.L1.List(i - 1) Or Val(F1.L1.List(i)) <> F1.L1.ItemData(i) Or F1.C1.List(i) <> F1.L1.List(i) Then bad = bad + 1
    Next
    Console.WriteLine F1.L1.ListCount & " " & F1.C1.ListCount & " bad " & bad
    F1.L1.ListIndex = 3000: F1.C1.ListIndex = 2999
    Console.WriteLine F1.L1.Text & " " & F1.C1.Text & " " & F1.L1.TopIndex
    F1.Show
    Dim t As Double: t = Timer: Do While Timer - t < 4: DoEvents: Loop
    Unload F1
End Sub
