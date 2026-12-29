Attribute VB_Name = "GL"
' The glyphs at the sizes of 96, 120, 144 and 192 dots per inch: Windows' (left) and ours (right), as out/gl.bmp
Option Explicit
Option Console
Private Declare Function DrawFrameControl Lib "user32" (ByVal Dc As LongPtr, ByVal R As LongPtr, ByVal T As Long, ByVal S As Long) As Long
Dim mX As Long, mY As Long
Sub Main()
    Dim n As Variant, s As Variant, x As Long, y As Long, h(0 To 12) As Long, f As Integer
    ProbeStart
    GlyphFill ProbeDc, 0, 0, 400, 400, 15
    For Each n In Array(13, 16, 20, 26)
        mX = 2
        For Each s In Array(1024, 1280, 1032, 4, 1028, 1284, 1540)
            Pair 4, s, n: mX = mX + n + 3
        Next
        mY = mY + n + 3
    Next
    For Each n In Array(17, 21, 26, 34)
        mX = 2
        For Each s In Array(0, 1, 2, 259, 8): Pair 3, s, n: mX = mX + n + 3: Next
        mY = mY + n + 3
    Next
    ProbeFlush
    f = FreeFile
    Open "out/gl.bmp" For Binary As #f
    Put #f, , CInt(&H4D42)
    h(0) = 54 + 640000: h(2) = 54: h(3) = 40: h(4) = 400: h(5) = -400: h(6) = &H200001: h(8) = 640000
    Put #f, , h
    For y = 0 To 399: For x = 0 To 399: Put #f, , ProbeAt(x, y): Next: Next
    Close #f
End Sub
Sub Pair(ByVal T As Long, ByVal S As Long, ByVal N As Long)
    Dim r(0 To 3) As Long
    r(0) = mX: r(1) = mY + 2: r(2) = mX + N: r(3) = mY + 2 + N
    DrawFrameControl ProbeDc, VarPtr(r(0)), T, S
    r(0) = mX + 200: r(2) = r(0) + N
    If T = 3 Then
        If S = 8 Then GlyphGrip ProbeDc, r Else GlyphScroll ProbeDc, r, S
    ElseIf S And 4 Then
        GlyphRadio ProbeDc, r, S
    Else
        GlyphCheck ProbeDc, r, S
    End If
End Sub
