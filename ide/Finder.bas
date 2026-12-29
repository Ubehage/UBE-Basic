Attribute VB_Name = "Finder"
' Looking for text in a TextBuffer.
Option Explicit

Public FindWhat As String
Public FindCase As Boolean
Public FindWord As Boolean
Public FindPattern As Boolean            ' with * ? # and [ ] as in Like

' The first place in the line Text from column From on (Back: the last one that ends at From or before), or -1; Size: how long it is.
Public Function PlaceIn(ByVal Text As String, ByVal From As Long, ByVal Back As Boolean, ByRef Size As Long) As Long
    Dim a As Long, b As Long, s As Long, c As Long
    PlaceIn = -1
    If FindWhat = "" Then Exit Function
    If FindPattern Then
        a = IIf(Back, From, From + 1): b = IIf(Back, 1, Len(Text)): s = IIf(Back, -1, 1)
        For c = a To b Step s
            Size = PatternSize(Text, c)
            If Size > 0 Then If Not Back Or c - 1 + Size <= From Then If IsWhole(Text, c, Size) Then PlaceIn = c - 1: Exit Function
        Next
        Exit Function
    End If
    Size = Len(FindWhat)
    c = From + 1
    If Back Then c = From - Size + 1
    Do
        If Back Then
            If c < 1 Then Exit Function
            c = InStrRev(Text, FindWhat, c + Size - 1, IIf(FindCase, vbBinaryCompare, vbTextCompare))
        Else
            If c > Len(Text) Then Exit Function
            c = InStr(c, Text, FindWhat, IIf(FindCase, vbBinaryCompare, vbTextCompare))
        End If
        If c = 0 Then Exit Function
        If IsWhole(Text, c, Size) Then PlaceIn = c - 1: Exit Function
        c = c + IIf(Back, -1, 1)
    Loop
End Function

' How many letters from C on the pattern takes (as few as it can), 0 for none.
Private Function PatternSize(ByVal Text As String, ByVal C As Long) As Long
    Dim n As Long, t As String, w As String
    t = Mid$(Text, C): w = FindWhat
    If Not FindCase Then t = LCase$(t): w = LCase$(w)
    If Not t Like w & "*" Then Exit Function
    For n = 1 To Len(t)
        If Left$(t, n) Like w Then PatternSize = n: Exit Function
    Next
End Function

Private Function IsWhole(ByVal Text As String, ByVal C As Long, ByVal Size As Long) As Boolean
    IsWhole = True
    If Not FindWord Then Exit Function
    If C > 1 Then If IsNameChar(AscW(Mid$(Text, C - 1, 1))) Then IsWhole = False
    If C + Size <= Len(Text) Then If IsNameChar(AscW(Mid$(Text, C + Size, 1))) Then IsWhole = False
End Function

' The next place in Buffer from L, C on, in the lines First to Last. L and C come back as its start.
Public Function FindFrom(ByVal Buffer As TextBuffer, ByRef L As Long, ByRef C As Long, ByVal Back As Boolean, ByVal First As Long, ByVal Last As Long, ByRef Size As Long) As Boolean
    Dim k As Long, p As Long
    k = L
    p = C
    Do While k >= First And k <= Last
        p = PlaceIn(Buffer.Item(k), p, Back, Size)
        If p >= 0 Then L = k: C = p: FindFrom = True: Exit Function
        k = k + IIf(Back, -1, 1)
        p = 0
        If Back And k >= First Then p = Len(Buffer.Item(k))
    Loop
End Function

' Puts Text in the place of all that is found in the lines First to Last: how many.
Public Function ReplaceAll(ByVal Buffer As TextBuffer, ByVal First As Long, ByVal Last As Long, ByVal Text As String) As Long
    Dim k As Long, p As Long, n As Long, t As String, r As String, from As Long
    Buffer.BeginGroup
    For k = First To Last
        t = Buffer.Item(k): r = "": from = 0
        Do
            p = PlaceIn(t, from, False, n)
            If p < 0 Then Exit Do
            r = r & Mid$(t, from + 1, p - from) & Text
            from = p + n
            ReplaceAll = ReplaceAll + 1
        Loop
        If from > 0 Then
            r = r & Mid$(t, from + 1)
            If r <> t Then Buffer.Change k, 0, k, Len(t), r
        End If
    Next
    Buffer.EndGroup
End Function
