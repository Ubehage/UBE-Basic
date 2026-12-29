Attribute VB_Name = "Threads"
' Six threads draw texts for some seconds, the first three the same ones at the same time, the others each in an order of its own.
' Every picture is compared with the one that a single thread made in a run of its own:
'   ./Threads alone > want.txt; ./Threads 10 want.txt        (10 seconds)
Option Explicit
Option Console

Private Const PICTURES As Long = 800
Private Const WIDE As Long = 400
Private Const HIGH As Long = 160

Private mWant(0 To PICTURES - 1) As Long
Private mUntil As Double

Private Function Memory() As Long
    Dim s As String, f As Integer
    f = FreeFile
    Open "/proc/self/statm" For Input As #f
    Line Input #f, s
    Close #f
    Memory = Val(Split(s, " ")(1)) * 4
End Function

' Draws picture N and gives a number made of all its pixels.
Private Function Picture(ByVal N As Long, ByVal Dc As LongLong, ByVal Bits As LongLong) As Long
    Dim s As String, name As String, f As LongLong, i As Long, sum As LongLong, r(0 To 3) As Long, high As Long
    name = Split("MS Sans Serif,Arial,Tahoma,Times New Roman,Courier New,Nosuch,Symbol,Arial", ",")(N And 7)
    high = 8 + (N \ 8) Mod 30
    If (N And 7) = 7 Then high = 110                         ' many large characters in one font: its pictures get thrown away now and then
    f = Win32.CreateFontW(-high, 0, 0, 0, IIf(N And 32, 700, 400), N And 64, N And 128, N And 256, 0, 0, 0, 0, 0, StrPtr(name))
    Win32.SelectObject Dc, f
    FillL Bits, WIDE * HIGH, &HFFFFFF
    s = "The &quick fox " & N & vbTab & ChrW$(1513) & ChrW$(1500) & ChrW$(1488 + N Mod 26) & " e" & ChrW$(769) & " AVA To"
    If (N And 7) = 7 Then s = ""
    For i = 0 To 9: s = s & ChrW$(19968 + (N * 10 + i) * 2): Next
    r(0) = 2: r(1) = 0: r(2) = WIDE - 2: r(3) = HIGH
    Select Case N Mod 3
    Case 0: Win32.DrawTextW Dc, StrPtr(s), Len(s), VarPtr(r(0)), &H50
    Case 1: Win32.TextOutW Dc, 5, 5, StrPtr(s), Len(s)
    Case 2: Win32.TabbedTextOutW Dc, 5, 5, StrPtr(s), Len(s), 0, 0, 0
    End Select
    Win32.SelectObject Dc, Win32.GetStockObject(13)
    Win32.DeleteObject f
    For i = 0 To WIDE * HIGH - 1
        sum = (sum * 31 + (PeekL(Bits + i * 4^) And &HFFFFFF)) And &HFFFFFFFFFFF^
    Next
    Picture = sum And &H7FFFFFFF
End Function

' Draws pictures First, First + Step ... until the time is over (Check) or once each: how many (+ 1000000 for each wrong one).
Function Work(ByVal First As Long, ByVal Step As Long, ByVal Check As Boolean) As Long
    Dim h(0 To 9) As Long, dc As LongLong, bits As LongLong, map As LongLong, n As Long, got As Long
    h(0) = 40: h(1) = WIDE: h(2) = -HIGH: h(3) = &H200001
    dc = Win32.CreateCompatibleDC(0)
    map = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    Win32.SelectObject dc, map
    n = First
    Do
        got = Picture(n, dc, bits)
        If Not Check Then
            mWant(n) = got
        ElseIf got <> mWant(n) Then
            Work = Work + 1000000
        End If
        Work = Work + 1
        n = (n + Step) Mod PICTURES
    Loop Until IIf(Check, Timer > mUntil, n = First)
    Win32.DeleteDC dc
    Win32.DeleteObject map
End Function

Sub Main()
    Dim t(0 To 5) As Thread, i As Long, s As String, a() As String, bad As Long, count As Long, half As Long
    Console.Show
    If Command$ = "alone" Then
        Work 0, 1, False
        For i = 0 To PICTURES - 1: Console.WriteLine CStr(mWant(i)): Next
        Exit Sub
    End If
    a = Split(Command$, " ")
    Open a(1) For Input As #1
    For i = 0 To PICTURES - 1: Line Input #1, s: mWant(i) = Val(s): Next
    Close #1
    For half = 1 To 2
        mUntil = Timer + Val(a(0)) / 2
        For i = 0 To 5: Set t(i) = CallNew Work(IIf(i < 3, 0, i * 100), Val(Split("1,1,1,1,7,799", ",")(i)), True): Next
        For i = 0 To 5
            t(i).Wait
            bad = bad + t(i).Result \ 1000000: count = count + t(i).Result Mod 1000000
        Next
        Console.WriteLine count & " pictures, " & bad & " differ, " & Memory() & " KB"
    Next
End Sub
