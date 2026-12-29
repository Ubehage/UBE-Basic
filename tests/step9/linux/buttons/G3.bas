Attribute VB_Name = "G3"
' DrawFrameControl against Glyphs.bas: argument "show" writes the first that differ
Option Explicit
Option Console
Private Declare Function DrawFrameControl Lib "user32" (ByVal Dc As LongPtr, ByVal R As LongPtr, ByVal T As Long, ByVal S As Long) As Long
Dim mBad As Long, mAll As Long
Sub Main()
    Dim n As Long, s As Variant, x As Variant, w As Long, h As Long
    Console.Show: ProbeStart
    For n = 6 To 60
        For Each s In Array(0, 1, 2, 3, 256, 257, 258, 259, 512, 513, 514, 515, 16384, 16385, 16897, 16643): One 3, s, n, n: Next
        One 3, 5, n, n: One 3, 256 + 5, n, n: One 3, 512 + 5, n, n
    Next
    For w = 9 To 40 Step 3: For h = 8 To 40 Step 5: For Each s In Array(0, 1, 2, 3, 5): One 3, s, w, h: Next: Next: Next
    Console.WriteLine "arrows " & mAll & " bad " & mBad: mAll = 0: mBad = 0
    For w = 13 To 14: For Each s In Array(0, 256, 512, 1024, 1280, 1536, 16384, 17408, 17664, 17920)
        For Each x In Array(0, 4, 8): One 4, s + x, w, 13: Next: Next: Next
    One 3, 8, 17, 17
    Console.WriteLine "boxes " & mAll & " bad " & mBad: mAll = 0: mBad = 0
    For w = 6 To 60 Step 5: For Each s In Array(0, 256, 512, 1024, 1280, 1536, 16384, 17408, 17664, 17920)
        One 4, 16 + s, w, 7 + w \ 2: Next: Next
    Console.WriteLine "push " & mAll & " bad " & mBad
End Sub
Sub One(ByVal T As Long, ByVal S As Long, ByVal W As Long, ByVal H As Long)
    Dim r(0 To 3) As Long, a(0 To 80) As String, y As Long, bad As Long
    mAll = mAll + 1
    ProbeClear
    r(0) = 1: r(1) = 1: r(2) = 1 + W: r(3) = 1 + H
    DrawFrameControl ProbeDc, VarPtr(r(0)), T, S
    ProbeFlush
    For y = 0 To H + 1: a(y) = ProbeRow(y, W + 2): Next
    ProbeClear
    If T = 3 Then
        If S = 8 Then
            GlyphGrip ProbeDc, r
        ElseIf (S And 7) = 5 Then
            GlyphCombo ProbeDc, r, S
        Else
            GlyphScroll ProbeDc, r, S
        End If
    ElseIf S And 16 Then
        GlyphButton ProbeDc, r, S
    ElseIf S And 4 Then
        GlyphRadio ProbeDc, r, S
    Else
        GlyphCheck ProbeDc, r, S
    End If
    ProbeFlush
    For y = 0 To H + 1
        If a(y) <> ProbeRow(y, W + 2) Then bad = bad + 1
    Next
    If bad = 0 Then Exit Sub
    mBad = mBad + 1
    If mBad > 6 Then Exit Sub
    Console.WriteLine T & " state " & Hex$(S) & " size " & W & " x " & H
    For y = 0 To H + 1: Console.WriteLine a(y) & "  " & ProbeRow(y, W + 2): Next
End Sub
