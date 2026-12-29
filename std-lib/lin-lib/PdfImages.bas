Attribute VB_Name = "PdfImages"
' Pictures in a PDF file: gray ones and those of black and white alone are made smaller, and each row is written as what it differs from its neighbors.
Option Explicit

' Two sums of all pixels: pictures with the same ones are the same picture.
Public Function PictureKey(ByVal Map As GdiBitmap) As String
    Dim p As LongLong, y As Long, a As LongLong, b As LongLong
    For y = 0 To Map.High - 1
        For p = Map.Row(y) To Map.Row(y) + (Map.Wide - 1) * 4^ Step 4
            a = (a * 31 + (MemLong(p) And 4294967295^)) And &HFFFFFFFFFFFF^
            b = (b * 131 + a) And &HFFFFFFFFFFFF^
        Next
    Next
    PictureKey = Map.Wide & " " & Map.High & " " & a & " " & b
End Function

' Writes the picture (32 bits for each pixel) and gives its object's number. Alpha: how much of the whole covers, 0 to 255; Own: each pixel has its own
' besides, its colors are times that.
Public Function WritePicture(ByVal File As PdfFile, ByVal Map As GdiBitmap, ByVal Alpha As Long, ByVal Own As Boolean) As Long
    Dim mask As Long, entries As String, sharp As Boolean, kind As Long, n As LongLong
    If Own Or Alpha < 255 Then
        mask = File.NewId()
        sharp = Alpha = 255 And IsSharp(Map)
        entries = "/Type/XObject/Subtype/Image/Width " & Map.Wide & "/Height " & Map.High
        If sharp Then
            File.StreamBegin mask, entries & "/ImageMask true/BitsPerComponent 1/Decode[1 0]"
        Else
            File.StreamBegin mask, entries & "/ColorSpace/DeviceGray/BitsPerComponent 8" & Better(Map.Wide, 1)
        End If
        WriteRows File, Map, IIf(sharp, 0, 1), True, Alpha, Own
        File.StreamEnd n
    End If
    kind = KindOf(Map, Own)
    WritePicture = File.NewId()
    entries = "/Type/XObject/Subtype/Image/Width " & Map.Wide & "/Height " & Map.High
    If mask <> 0 Then entries = entries & IIf(sharp, "/Mask ", "/SMask ") & mask & " 0 R"
    File.StreamBegin WritePicture, entries & "/ColorSpace/" & IIf(kind = 3, "DeviceRGB", "DeviceGray") & "/BitsPerComponent " & IIf(kind = 0, "1", "8" & Better(Map.Wide, kind))
    WriteRows File, Map, kind, False, 255, Own
    File.StreamEnd n
End Function

Private Function Better(ByVal Wide As Long, ByVal Parts As Long) As String
    Better = "/DecodeParms<</Predictor 15/Columns " & Wide & "/Colors " & Parts & ">>"
End Function

' Every pixel covers all or nothing.
Private Function IsSharp(ByVal Map As GdiBitmap) As Boolean
    Dim p As LongLong, y As Long
    For y = 0 To Map.High - 1
        For p = Map.Row(y) + 3 To Map.Row(y) + (Map.Wide - 1) * 4^ + 3 Step 4
            If MemByte(p) <> 0 And MemByte(p) <> 255 Then Exit Function
        Next
    Next
    IsSharp = True
End Function

' 0: only black and white, 1: only grays, 3: colors.
Private Function KindOf(ByVal Map As GdiBitmap, ByVal Own As Boolean) As Long
    Dim p As LongLong, y As Long, v As Long
    For y = 0 To Map.High - 1
        For p = Map.Row(y) To Map.Row(y) + (Map.Wide - 1) * 4^ Step 4
            v = MemLong(p) And &HFFFFFF
            If v <> 0 And v <> &HFFFFFF Then
                If (v And &HFFFF&) <> v \ 256 Then KindOf = 3: Exit Function
                KindOf = 1
            End If
        Next
    Next
    If Own And KindOf = 0 Then KindOf = 1
End Function

' Kind: as KindOf says. Cover: not the colors but how much of them.
Private Sub WriteRows(ByVal File As PdfFile, ByVal Map As GdiBitmap, ByVal Kind As Long, ByVal Cover As Boolean, ByVal Alpha As Long, ByVal Own As Boolean)
    Dim room As LongLong, row As LongLong, last As LongLong, y As Long, n As LongLong, t As LongLong
    n = CLngLng(Map.Wide) * IIf(Kind = 0, 1, Kind)
    room = MemAlloc(n * 6 + 6)                              ' this row, the one before, and four ways to write it
    row = room: last = room + n
    MemZero last, n
    For y = 0 To Map.High - 1
        TakeRow Map, y, row, Kind, Cover, Alpha, Own
        If Kind = 0 Then
            PackBits row, Map.Wide
            File.StreamBytes row, (Map.Wide + 7) \ 8
        Else
            BestRow File, row, last, room + n * 2, n, Kind
            t = row: row = last: last = t
        End If
    Next
    MemFree room
End Sub

' A row as bytes, for each pixel one or red, green and blue.
Private Sub TakeRow(ByVal Map As GdiBitmap, ByVal Y As Long, ByVal P As LongLong, ByVal Kind As Long, ByVal Cover As Boolean, ByVal Alpha As Long, ByVal Own As Boolean)
    Dim s As LongLong, a As Long, r As Long, g As Long, b As Long
    For s = Map.Row(Y) To Map.Row(Y) + (Map.Wide - 1) * 4^ Step 4
        If Cover Then
            If Own Then a = MemByte(s + 3) Else a = 255
            MemByte(P) = (a * Alpha + 127) \ 255
            P = P + 1
        Else
            b = MemByte(s): g = MemByte(s + 1): r = MemByte(s + 2)
            If Own Then
                a = MemByte(s + 3)
                If a = 0 Then
                    r = 0: g = 0: b = 0
                ElseIf a < 255 Then
                    r = Whole(r, a): g = Whole(g, a): b = Whole(b, a)
                End If
            End If
            If Kind = 3 Then
                MemByte(P) = r: MemByte(P + 1) = g: MemByte(P + 2) = b
                P = P + 3
            Else
                MemByte(P) = g
                P = P + 1
            End If
        End If
    Next
End Sub

' A color before it was made less by its alpha.
Private Function Whole(ByVal V As Long, ByVal A As Long) As Long
    Whole = (V * 255 + A \ 2) \ A
    If Whole > 255 Then Whole = 255
End Function

' Bytes of 0 and more become bits.
Private Sub PackBits(ByVal P As LongLong, ByVal N As Long)
    Dim i As Long, v As Long, d As LongLong
    d = P
    For i = 0 To N - 1
        v = v * 2
        If MemByte(P + i) <> 0 Then v = v + 1
        If (i And 7) = 7 Then MemByte(d) = v: d = d + 1: v = 0
    Next
    If (N And 7) <> 0 Then MemByte(d) = v * 2 ^ (8 - (N And 7))
End Sub

' Writes a row in the way with the smallest differences: as it is, or less the pixel to the left, above, or the likelier of these (as PNG files have it).
Private Sub BestRow(ByVal File As PdfFile, ByVal Row As LongLong, ByVal Last As LongLong, ByVal Room As LongLong, ByVal N As LongLong, ByVal Parts As Long)
    Dim i As LongLong, v As Long, a As Long, b As Long, c As Long, sum(0 To 3) As LongLong, k As Long, best As Long, p(0 To 3) As LongLong, d As Long
    For k = 0 To 3
        p(k) = Room + k * (N + 1)
        MemByte(p(k)) = Choose(k + 1, 0, 1, 2, 4)
    Next
    For i = 0 To N - 1
        v = MemByte(Row + i): b = MemByte(Last + i)
        If i >= Parts Then a = MemByte(Row + i - Parts): c = MemByte(Last + i - Parts)
        MemByte(p(0) + i + 1) = v
        sum(0) = sum(0) + IIf(v < 128, v, 256 - v)
        d = (v - a) And 255
        MemByte(p(1) + i + 1) = d
        sum(1) = sum(1) + IIf(d < 128, d, 256 - d)
        d = (v - b) And 255
        MemByte(p(2) + i + 1) = d
        sum(2) = sum(2) + IIf(d < 128, d, 256 - d)
        d = (v - Likely(a, b, c)) And 255
        MemByte(p(3) + i + 1) = d
        sum(3) = sum(3) + IIf(d < 128, d, 256 - d)
    Next
    For k = 1 To 3
        If sum(k) < sum(best) Then best = k
    Next
    File.StreamBytes p(best), N + 1
End Sub

Private Function Likely(ByVal A As Long, ByVal B As Long, ByVal C As Long) As Long
    Dim x As Long, y As Long, z As Long
    x = Abs(B - C): y = Abs(A - C): z = Abs(A + B - 2 * C)
    If x <= y And x <= z Then
        Likely = A
    ElseIf y <= z Then
        Likely = B
    Else
        Likely = C
    End If
End Function
