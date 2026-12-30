Attribute VB_Name = "GdiText"
' Text for forms on Linux: procedures with the names, parameters and meaning of Windows' own (compiler/DESIGN.md "Forms on Linux"). Here is
' where each character goes: lines, words, tabs, places in a rectangle. FontLook.cls knows how wide characters are, and draws them.
Option Explicit

Private Const DT_CENTER As Long = 1
Private Const DT_RIGHT As Long = 2
Private Const DT_VCENTER As Long = 4
Private Const DT_BOTTOM As Long = 8
Private Const DT_WORDBREAK As Long = &H10
Private Const DT_SINGLELINE As Long = &H20
Private Const DT_EXPANDTABS As Long = &H40
Private Const DT_NOCLIP As Long = &H100
Private Const DT_EXTERNALLEADING As Long = &H200
Private Const DT_CALCRECT As Long = &H400
Private Const DT_NOPREFIX As Long = &H800
Private Const DT_EDITCONTROL As Long = &H2000
Private Const DT_END_ELLIPSIS As Long = &H8000&
Private Const DT_RTLREADING As Long = &H20000
Private Const DT_WORD_ELLIPSIS As Long = &H40000
Private Const DT_HIDEPREFIX As Long = &H100000
Private Const DT_PREFIXONLY As Long = &H200000
Private Const LETTERS As String = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ"
Private Const DOTS As String = "..."

' A paragraph of DrawText: the characters without the & signs, how far each one goes, and how a line of it is found.
Private Type Piece
    Font As FontLook
    Dc As LongLong
    Flags As Long
    Text As LongLong              ' the characters, 2 bytes each
    Steps As LongLong             ' the width of each, 4 bytes
    Count As Long
    Marks As LongLong             ' 1 for a character with a line under it, 1 byte
    Tabs As Long                  ' the width of a tab stop, 0: tabs are nothing special
    Wide As Long                  ' of the rectangle
    Ended As Boolean              ' by a line end, not by the end of the text
    Extra As Boolean              ' an empty line follows, from what did not fit
    Dots As Long                  ' how wide "..." is, 0: long lines stay whole
    Cut As Boolean                ' "..." is written over the text behind the line's end
    Behind(0 To 2) As Integer     ' that text
End Type

Public Function GetTextMetricsW(ByVal hDC As LongPtr, ByVal lptm As LongPtr) As Long
    FontAt(hDC).Metrics lptm
    GetTextMetricsW = 1
End Function

' How wide a letter is on average.
Private Function LetterWide(ByVal F As FontLook) As Long
    LetterWide = (F.Measure(StrPtr(LETTERS), 52, False, 0) \ 26 + 1) \ 2
End Function

' ---------------------------------------------------------------- one line

Public Function TextOutW(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpString As LongPtr, ByVal c As Long) As Long
    Dim f As FontLook, how As Long
    TextOutW = 1
    If c <= 0 Then Exit Function
    Set f = FontAt(hDC)
    how = Gdi.GetTextAlign(hDC)
    If how And 2 Then x = x - f.Measure(lpString, c, False, 0) \ IIf(how And 4, 2, 1)
    If how And 8 Then y = y - IIf(how And 16, f.Ascent, f.High)
    f.Draw hDC, x, y, lpString, c, False
End Function

Public Function GetTextExtentPoint32W(ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal c As Long, ByVal psizl As LongPtr) As Long
    GetTextExtentPoint32W = GetTextExtentExPointW(hDC, lpString, c, 0, 0, 0, psizl)
End Function

' lpnFit (0: not asked for) gets how many characters fit in nMaxExtent; lpnDx (0) the width of the text up to and with each of them.
Public Function GetTextExtentExPointW(ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal cchString As Long, ByVal nMaxExtent As Long, _
    ByVal lpnFit As LongPtr, ByVal lpnDx As LongPtr, ByVal lpSize As LongPtr) As Long
    Dim f As FontLook, all As Long, few(0 To 127) As Long, steps As LongLong, i As Long, w As Long, fit As Long
    MemLong(lpSize) = 0: MemLong(lpSize + 4) = 0
    If lpnFit <> 0 Then MemLong(lpnFit) = 0
    GetTextExtentExPointW = 1
    If cchString = 0 Then Exit Function
    Set f = FontAt(hDC)
    If lpnFit = 0 And lpnDx = 0 Then
        all = f.Measure(lpString, cchString, False, 0)
    Else
        steps = lpnDx
        If steps = 0 Then
            steps = VarPtr(few(0))
            If cchString > 128 Then steps = MemAlloc(cchString * 4&)
        End If
        all = f.Measure(lpString, cchString, False, steps)
        fit = cchString
        For i = 0 To cchString - 1
            w = w + MemLong(steps + i * 4&)
            If w > nMaxExtent And lpnFit <> 0 Then fit = i: Exit For
            If lpnDx <> 0 Then MemLong(lpnDx + i * 4&) = w
        Next
        If steps <> lpnDx And steps <> VarPtr(few(0)) Then MemFree steps
    End If
    If lpnFit <> 0 Then MemLong(lpnFit) = fit
    MemLong(lpSize) = all
    MemLong(lpSize + 4) = f.High
End Function

' How far the character At of a line of N characters stands from the left side of the line, as TextOut draws it.
Public Function PlaceOfChar(ByVal Dc As LongLong, ByVal P As LongLong, ByVal N As Long, ByVal At As Long) As Long
    Dim f As FontLook, steps As LongLong, fromRight As Boolean
    Set f = FontAt(Dc)
    fromRight = (Gdi.GetTextAlign(Dc) And 256) <> 0
    If Not fromRight Then If Not HasRightToLeft(P, N) Then PlaceOfChar = f.Measure(P, At, False, 0): Exit Function
    steps = MemAlloc(N * 8^)
    f.Measure P, N, False, steps
    PlacesOf P, N, fromRight, steps, steps + N * 4^
    PlaceOfChar = MemLong(steps + (CLngLng(N) + At) * 4)
    MemFree steps
End Function

' Where a text of Wide pixels goes that follows a tab at X. Stops: Count of them at List; one alone is repeated; after the last one (or without any)
' every Every pixels. The text ends at a negative stop, if it has room before it.
Private Function NextStop(ByVal X As Long, ByVal Wide As Long, ByVal Every As Long, ByVal Count As Long, ByVal List As LongLong) As Long
    Dim i As Long, s As Long
    If Count = 1 Then
        s = MemLong(List)
        If s < 0 Then NextStop = (Int((X + Wide) / -s) + 1) * -s - Wide: Exit Function
        If s > 0 Then Every = s
    Else
        For i = 0 To Count - 1
            s = MemLong(List + i * 4&)
            If s < 0 Then s = -s - Wide
            If s > X Then NextStop = s: Exit Function
        Next
    End If
    NextStop = (Int(X / Every) + 1) * Every
End Function

' What a tab skips has the background's color, when texts have a background (OPAQUE).
Private Sub Gap(ByVal Dc As LongLong, ByVal F As FontLook, ByVal X1 As Long, ByVal X2 As Long, ByVal Y As Long)
    Dim color As Long, back As Long, mode As Long
    DcTextLook Dc, color, back, mode
    If mode = 2 Then GdiFill Dc, X1, Y, X2, Y + F.High, back
End Sub

' TabbedTextOut (Draw) and GetTabbedTextExtent: the width. With TA_RTLREADING it goes to the left from X on.
Private Function Tabbed(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal P As LongLong, ByVal N As Long, ByVal Count As Long, _
    ByVal List As LongLong, ByVal Origin As Long, ByVal Draw As Boolean) As Long
    Dim f As FontLook, i As Long, from As Long, at As Long, w As Long, isTab As Boolean, last As Long, turned As Boolean
    Set f = FontAt(Dc)
    turned = (Gdi.GetTextAlign(Dc) And 256) <> 0
    at = X
    For i = 0 To N
        isTab = True
        If i < N Then isTab = MemInteger(P + i * 2&) = 9
        If isTab Then
            w = 0
            If i > from Then w = f.Measure(P + from * 2&, i - from, True, 0)
            If from > 0 Then
                last = at
                at = Origin + NextStop(at - Origin, w, LetterWide(f) * 8, Count, List)
                If Draw Then If turned Then Gap Dc, f, 2 * X - at, 2 * X - last, Y Else Gap Dc, f, last, at, Y
            End If
            If Draw And i > from Then f.Draw Dc, IIf(turned, 2 * X - at - w, at), Y, P + from * 2&, i - from, True
            at = at + w
            from = i + 1
        End If
    Next
    Tabbed = (at - X And 65535) Or f.High * 65536
End Function

Public Function TabbedTextOutW(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpString As LongPtr, _
    ByVal chCount As Long, ByVal nTabPositions As Long, ByVal lpnTabStopPositions As LongPtr, ByVal nTabOrigin As Long) As Long
    TabbedTextOutW = Tabbed(hDC, x, y, lpString, chCount, nTabPositions, lpnTabStopPositions, nTabOrigin, True)
End Function

Public Function GetTabbedTextExtentW(ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal chCount As Long, _
    ByVal nTabPositions As Long, ByVal lpnTabStopPositions As LongPtr) As Long
    GetTabbedTextExtentW = Tabbed(hDC, 0, 0, lpString, chCount, nTabPositions, lpnTabStopPositions, 0, False)
End Function

' ---------------------------------------------------------------- DrawText

Public Function DrawTextW(ByVal hDC As LongPtr, ByVal lpchText As LongPtr, ByVal cchText As Long, ByVal lprc As LongPtr, ByVal format As Long) As Long
    Dim k As Piece, n As Long, r(0 To 3) As Long, step As Long, p As LongLong, last As LongLong, most As Long, below As Boolean
    Dim from As Long, upto As Long, after As Long, w As Long, high As Long, saved As Long, x As Long, few(0 To 359) As Long, align As Long
    n = cchText
    If n = -1 Then
        n = 0
        Do While MemInteger(lpchText + n * 2&) <> 0: n = n + 1: Loop
    End If
    If n = 0 Then Exit Function
    MemCopy VarPtr(r(0)), lprc, 16
    Set k.Font = FontAt(hDC)
    k.Dc = hDC
    k.Wide = r(2) - r(0)
    If k.Wide <= 0 And (format And DT_WORDBREAK) <> 0 Then DrawTextW = 1: Exit Function
    r(2) = r(2) - k.Font.Overhang: k.Wide = r(2) - r(0)
    If format And DT_SINGLELINE Then format = format And Not DT_WORDBREAK
    k.Flags = format
    If format And DT_EXPANDTABS Then
        k.Tabs = k.Font.Average * 8
        If format And DT_EDITCONTROL Then k.Tabs = LetterWide(k.Font) * 8
    End If
    align = Gdi.GetTextAlign(hDC)
    If (format And DT_RTLREADING) <> 0 Then Gdi.SetTextAlign hDC, align Or 256
    k.Text = VarPtr(few(0))
    If n > 200 Then k.Text = MemAlloc(n * 7& + 12)
    k.Steps = k.Text + n * 2& + 8
    If n <= 200 Then k.Steps = k.Text + 408
    k.Marks = k.Steps + n * 4&
    If format And (DT_END_ELLIPSIS Or DT_WORD_ELLIPSIS) Then k.Dots = k.Font.Measure(StrPtr(DOTS), 3, True, 0)
    step = k.Font.High
    If format And DT_EXTERNALLEADING Then step = step + k.Font.Leading
    If (format And (DT_NOCLIP Or DT_CALCRECT)) = 0 Then
        saved = Win32.SaveDC(hDC)
        Win32.IntersectClipRect hDC, r(0), r(1), r(2) + k.Font.Overhang, r(3)
    End If
    If format And DT_SINGLELINE Then
        If (format And (DT_BOTTOM Or DT_VCENTER)) = DT_BOTTOM Then
            high = r(3) - r(1) - step
        ElseIf (format And (DT_BOTTOM Or DT_VCENTER)) = DT_VCENTER Then
            high = (r(3) - r(1) - step) \ 2
        End If
    End If
    last = lpchText + n * 2&
Again:
    p = lpchText
    Do
        TakeParagraph k, p, last, 0
        from = 0
        Do
            TakeLine k, from, upto, after, w
            below = high + step + IIf(format And DT_EDITCONTROL, k.Font.High, 0) > r(3) - r(1) And saved <> 0      ' (no line after this one is seen)
            If k.Dots > 0 Then
                If below And (format And DT_END_ELLIPSIS) <> 0 And (after < k.Count Or p < last) Then TakeRest k, p, last, from, upto, after, w
                If w > k.Wide And ((format And DT_WORD_ELLIPSIS) <> 0 Or (after = k.Count And p = last)) Then CutLine k, from, upto, w
            End If
            If w > most Then most = w
            If (format And DT_CALCRECT) = 0 Then
                x = r(0)
                If format And DT_CENTER Then
                    x = x + Int((k.Wide - w) / 2)
                ElseIf format And DT_RIGHT Then
                    x = r(2) - w
                End If
                DrawLine k, x, r(1) + high, from, upto, w
                If k.Cut Then MemCopy k.Text + upto * 2& - 6, VarPtr(k.Behind(0)), 6: k.Cut = False
            End If
            high = high + step
            from = after
            If below Then p = last: k.Extra = False: Exit Do
        Loop While from < k.Count Or k.Extra
    Loop While p < last
    If (format And (DT_SINGLELINE Or DT_EDITCONTROL)) = 0 Then                 ' a line end at the end
        If MemInteger(last - 2) = 13 Or MemInteger(last - 2) = 10 Then high = high + step
    End If
    If (format And (DT_CALCRECT Or DT_WORDBREAK)) = (DT_CALCRECT Or DT_WORDBREAK) And most > k.Wide Then
        k.Wide = most                                 ' (a long word makes all lines as wide)
        high = 0
        GoTo Again
    End If
    If saved <> 0 Then Win32.RestoreDC hDC, saved
    Gdi.SetTextAlign hDC, align
    If format And DT_CALCRECT Then
        MemLong(lprc + 8) = r(0) + most + k.Font.Overhang
        MemLong(lprc + 12) = r(1) + high
    End If
    If k.Text <> VarPtr(few(0)) Then MemFree k.Text
    If high = 0 Then high = 1
    DrawTextW = high
End Function

' Adds to N characters those from P to the end of the line (P: then after it) or to Last.
Private Sub TakeParagraph(ByRef K As Piece, ByRef P As LongLong, ByVal Last As LongLong, ByVal N As Long)
    Dim c As Long, mark As Long
    K.Ended = False
    Do While P < Last
        c = MemInteger(P): mark = 0
        P = P + 2
        If (c = 13 Or c = 10) And (K.Flags And DT_SINGLELINE) = 0 Then
            If P < Last Then
                If MemInteger(P) = 23 - c Then P = P + 2          ' (CR LF and LF CR are one end)
            End If
            K.Ended = True
            Exit Do
        End If
        If c = 38 And (K.Flags And DT_NOPREFIX) = 0 Then
            If P >= Last Then Exit Do
            c = MemInteger(P)
            If (c = 13 Or c = 10) And (K.Flags And DT_SINGLELINE) = 0 Then GoTo Skipped
            P = P + 2
            If c <> 38 Then mark = 1
        End If
        MemByte(K.Marks + n) = mark
        MemInteger(K.Text + n * 2&) = c
        n = n + 1
Skipped:
    Loop
    K.Count = n
    If n > 0 Then K.Font.Measure K.Text, n, True, K.Steps
End Sub

' The line that starts at From: up to which character it is seen (UpTo), where the next one starts (After), how wide it is.
Private Sub TakeLine(ByRef K As Piece, ByVal From As Long, ByRef UpTo As Long, ByRef After As Long, ByRef Wide As Long)
    Dim i As Long, c As Long, x As Long, step As Long, word As Long, before As Long, start As Long, blank As Boolean, breaks As Boolean, chars As Boolean
    breaks = (K.Flags And DT_WORDBREAK) <> 0
    chars = (K.Flags And (DT_EDITCONTROL Or DT_WORD_ELLIPSIS)) = DT_EDITCONTROL
    K.Extra = False
    word = From                                       ' where the last word starts, the width before it (start) and before its blank
    For i = From To K.Count - 1
        c = MemInteger(K.Text + i * 2&)
        step = StepOf(K, i, From)
        If c = 9 And K.Tabs > 0 Then step = K.Tabs - x Mod K.Tabs
        blank = (c = 32 Or c = 9) And MemByte(K.Marks + i) = 0
        If breaks And x + step > K.Wide Then
            If i = From Then
                If chars And x + step > K.Wide + K.Font.Overhang Then      ' (not even one character fits)
                    UpTo = i + 1: After = i + 1: Wide = step
                    K.Extra = After = K.Count And K.Ended
                    Exit Sub
                End If
            ElseIf Not blank Then
                If word > From Then
                    UpTo = word: After = word: Wide = start
                    If (K.Flags And (DT_CENTER Or DT_RIGHT)) <> 0 Then UpTo = word - 1: Wide = before    ' (without the blank)
                    Exit Sub
                ElseIf chars And x + step > K.Wide + K.Font.Overhang Then
                    UpTo = i: After = i: Wide = x
                    Exit Sub
                End If
            ElseIf K.Flags And DT_RIGHT Then
                UpTo = i: After = i: Wide = x
                If word = i Then UpTo = i - 1: Wide = before
                Exit Sub
            End If
            If blank And i > From Then
                UpTo = i: After = i + 1: Wide = x        ' the blank goes away with the end of the line
                If word = i And (K.Flags And DT_CENTER) <> 0 Then Wide = before
                K.Extra = After = K.Count And K.Ended
                Exit Sub
            End If
        End If
        If c = 32 Or c = 9 Then
            word = i + 1: before = x: start = x + step
        End If
        x = x + step
    Next
    UpTo = K.Count: After = K.Count: Wide = x
    If breaks And x > K.Wide And From < K.Count Then
        K.Extra = K.Ended
        If K.Ended And word = K.Count And (K.Flags And (DT_CENTER Or DT_RIGHT)) <> 0 Then UpTo = word - 1: Wide = before
    End If
End Sub

' Makes a line so short that "..." fits after it, but not shorter than one character.
Private Sub CutLine(ByRef K As Piece, ByVal From As Long, ByRef UpTo As Long, ByRef Wide As Long)
    Dim i As Long, step As Long, x As Long
    For i = From To UpTo - 1
        step = StepOf(K, i, From)
        If K.Tabs > 0 And MemInteger(K.Text + i * 2&) = 9 Then step = K.Tabs - x Mod K.Tabs
        If i > From And x + step + K.Dots > K.Wide + K.Font.Overhang Then Exit For
        x = x + step
    Next
    If K.Extra And MemInteger(K.Text + UpTo * 2& - 2) <> 32 Then K.Extra = False
    MemCopy VarPtr(K.Behind(0)), K.Text + i * 2&, 6
    MemCopy K.Text + i * 2&, StrPtr(DOTS), 6
    MemByte(K.Marks + i) = 0: MemByte(K.Marks + i + 1) = 0: MemByte(K.Marks + i + 2) = 0
    x = x - K.Font.Measure(K.Text + i * 2& - 2, 1, True, 0) + K.Font.Measure(K.Text + i * 2& - 2, 4, True, 0)
    UpTo = i + 3: Wide = x
    K.Cut = True
End Sub

' Lays the rest of the text out as one line, from From on.
Private Sub TakeRest(ByRef K As Piece, ByRef P As LongLong, ByVal Last As LongLong, ByVal From As Long, ByRef UpTo As Long, _
    ByRef After As Long, ByRef Wide As Long)
    Dim flags As Long
    flags = K.Flags
    K.Flags = (flags Or DT_SINGLELINE) And Not DT_WORDBREAK
    TakeParagraph K, P, Last, K.Count
    TakeLine K, From, UpTo, After, Wide
    K.Flags = flags
End Sub

' How far character I goes in a line or a part of one that starts at First.
Private Function StepOf(ByRef K As Piece, ByVal I As Long, ByVal First As Long) As Long
    If I = First And I > 0 Then StepOf = K.Font.Measure(K.Text + I * 2&, 1, True, 0) Else StepOf = MemLong(K.Steps + I * 4&)
End Function

Private Sub DrawLine(ByRef K As Piece, ByVal X As Long, ByVal Y As Long, ByVal From As Long, ByVal UpTo As Long, ByVal All As Long)
    Dim i As Long, start As Long, at As Long, isTab As Boolean, pen As Long, w As Long, under As Long, wide As Long, drawn As Boolean
    Dim marked As Long, fromRight As Boolean
    fromRight = (Gdi.GetTextAlign(K.Dc) And 256) <> 0
    marked = -1
    drawn = (K.Flags And (DT_PREFIXONLY Or DT_NOPREFIX Or DT_HIDEPREFIX)) <> DT_PREFIXONLY
    at = X: start = From: pen = X
    For i = From To UpTo
        isTab = False
        If i < UpTo And K.Tabs > 0 Then isTab = MemInteger(K.Text + i * 2&) = 9
        If i = UpTo Or isTab Then
            If fromRight And K.Tabs > 0 Then at = 2 * X + All - pen        ' (the parts between the tabs begin at the right side)
            If i > start And drawn Then K.Font.Draw K.Dc, at, Y, K.Text + start * 2&, i - start, True
            If marked >= start Then
                If fromRight Or HasRightToLeft(K.Text + start * 2&, i - start) Then
                    under = at + PlaceOfChar(K.Dc, K.Text + start * 2&, i - start, marked - start)
                    wide = K.Font.Measure(K.Text + marked * 2&, 1, True, 0)
                End If
            End If
            start = i + 1
            If isTab Then
                at = pen + K.Tabs - (pen - X) Mod K.Tabs
                If fromRight Then Gap K.Dc, K.Font, 2 * X + All - at, 2 * X + All - pen, Y Else Gap K.Dc, K.Font, pen, at, Y
                pen = at
            End If
        Else
            w = StepOf(K, i, start)
            pen = pen + w
            If MemByte(K.Marks + i) = 1 Then              ' (only the last one of a line counts)
                marked = i
                under = pen - K.Font.Measure(K.Text + i * 2&, 1, True, 0)
                wide = pen - under
                If i < UpTo - 1 Then wide = wide + StepOf(K, i + 1, start) - K.Font.Measure(K.Text + i * 2& + 2, 1, True, 0)
            End If
        End If
    Next
    If wide > 0 And (K.Flags And DT_HIDEPREFIX) = 0 Then
        Y = Y + K.Font.Ascent + 1
        GdiFill K.Dc, under, Y, under + wide, Y + 1, K.Font.Ink(K.Dc)
    End If
End Sub
