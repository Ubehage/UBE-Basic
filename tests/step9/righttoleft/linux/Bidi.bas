Attribute VB_Name = "Bidi"
Option Explicit
' Draws random strings as Windows does (TextOut, both reading directions) and character by character at the places of FontText.PlacesOf.
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As LongPtr) As LongPtr
Private Declare Function CreateDIBSection Lib "gdi32" (ByVal hDC As LongPtr, ByVal pbmi As LongPtr, ByVal usage As Long, ByRef Bits As LongPtr, ByVal hSection As LongPtr, ByVal offset As Long) As LongPtr
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As LongPtr, ByVal h As LongPtr) As LongPtr
Private Declare Function PatBlt Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal rop As Long) As Long
Private Declare Function TextOutW Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare Function SetTextAlign Lib "gdi32" (ByVal hDC As LongPtr, ByVal a As Long) As Long
Private Declare Function SetBkMode Lib "gdi32" (ByVal hDC As LongPtr, ByVal a As Long) As Long
Private Declare Function GdiFlush Lib "gdi32" () As Long
Private Declare Function GetTextExtentPoint32W Lib "gdi32" (ByVal hDC As LongPtr, ByVal s As LongPtr, ByVal c As Long, ByVal p As LongPtr) As Long
Private Declare Function CreateFontW Lib "gdi32" (ByVal cHeight As Long, ByVal cWidth As Long, ByVal cEscapement As Long, ByVal cOrientation As Long, _
    ByVal cWeight As Long, ByVal bItalic As Long, ByVal bUnderline As Long, ByVal bStrikeOut As Long, ByVal iCharSet As Long, _
    ByVal iOutPrecision As Long, ByVal iClipPrecision As Long, ByVal iQuality As Long, ByVal iPitchAndFamily As Long, ByVal pszFaceName As LongPtr) As LongPtr
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef d As Any, ByVal s As LongPtr, ByVal n As LongPtr)
Private mDc As LongPtr, mBits As LongPtr
Private a(0 To 39999) As Byte, b(0 To 39999) As Byte

Private Function Code(ByVal s As String) As String
    Dim i As Long, c As Long
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c >= &H5D0 And c <= &H5EA Then
            Code = Code & Chr$(c - &H5D0 + 65)
        ElseIf c > 127 Or c < 32 Then
            Code = Code & "<" & Hex$(c) & ">"
        Else
            Code = Code & ChrW$(c)
        End If
    Next
End Function

' What stands in a(): one of the characters of S in each cell of 8 pixels.
Private Function Seen(ByVal S As String) As String
    Dim i As Long, k As Long, j As Long, y As Long, x As Long, same As Boolean, c As Long, m As Long
    For k = 0 To Len(S) - 1
        For i = 1 To Len(S) * 2
            c = AscW(Mid$(S, (i + 1) \ 2, 1)): If (i And 1) = 0 Then c = Mirror(c)
            PatBlt mDc, 0, 0, 400, 25, &HFF0062
            TextOutW mDc, 5 + k * 8, 2, StrPtr(ChrW$(c)), 1
            Call GdiFlush: CopyMemory b(0), mBits, 40000
            same = True
            For y = 0 To 24: For x = 5 + k * 8 To 12 + k * 8
                If a(y * 1600 + x * 4) <> b(y * 1600 + x * 4) Then same = False: Exit For
            Next: If Not same Then Exit For
            Next
            If same Then Seen = Seen & ChrW$(c): Exit For
        Next
        If Not same Then Seen = Seen & "?"
    Next
End Function

Sub Main()
    Dim h(0 To 9) As Long, n As Long, t As Long, s As String, k As Long, i As Long, rtl As Long, bad(0 To 1) As Long, same As Boolean
    Dim steps(0 To 99) As Long, places(0 To 99) As Long, size(0 To 1) As Long, c As Long, kinds As String, ord(0 To 99) As Long, r As String
    mDc = CreateCompatibleDC(0)
    h(0) = 40: h(1) = 400: h(2) = -25: h(3) = &H200001
    SelectObject mDc, CreateDIBSection(mDc, VarPtr(h(0)), 0, mBits, 0, 0)
    SelectObject mDc, CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 3, 0, StrPtr("Courier New"))
    SetBkMode mDc, 1
    Console.Show
    Console.WriteLine "dc " & (mDc <> 0) & " bits " & (mBits <> 0)
    Rnd -1: Randomize 5
    kinds = Command$
    For t = 1 To 6000
        n = 1 + Int(Rnd * 12): s = ""
        For i = 1 To n
            k = Int(Rnd * 10)
            Select Case k
            Case 0 To 2: s = s & ChrW$(&H5D0 + Int(Rnd * 27))
            Case 3, 4: s = s & Chr$(97 + Int(Rnd * 26))
            Case 5, 6: s = s & Chr$(48 + Int(Rnd * 10))
            Case 7: s = s & " "
            Case Else: s = s & Mid$(IIf(kinds = "", ".,:-+/%$!()[]&", kinds), 1 + Int(Rnd * IIf(kinds = "", 14, Len(kinds))), 1)
            End Select
        Next
        For i = 0 To n - 1
            GetTextExtentPoint32W mDc, StrPtr(s) + i * 2, 1, VarPtr(size(0)): steps(i) = size(0)
        Next
        If t = 1 Then Console.WriteLine "measured " & Code(s)
        For rtl = 0 To 1
            PatBlt mDc, 0, 0, 400, 25, &HFF0062
            SetTextAlign mDc, rtl * 256
            TextOutW mDc, 5, 2, StrPtr(s), n
            Call GdiFlush: CopyMemory a(0), mBits, 40000
            PatBlt mDc, 0, 0, 400, 25, &HFF0062
            SetTextAlign mDc, 0
            PlacesOf StrPtr(s), n, rtl = 1, VarPtr(steps(0)), VarPtr(places(0))
            OrderOf StrPtr(s), n, rtl = 1, VarPtr(ord(0))
            For i = 0 To n - 1
                k = ord(i) And Not &H40000000
                c = AscW(Mid$(s, k + 1, 1))
                If ord(i) >= &H40000000 Then c = Mirror(c)
                TextOutW mDc, 5 + places(k), 2, StrPtr(ChrW$(c)), 1
            Next
            Call GdiFlush: CopyMemory b(0), mBits, 40000
            same = True
            For i = 0 To 39999
                If a(i) <> b(i) Then same = False: Exit For
            Next
            If Not same Then
                bad(rtl) = bad(rtl) + 1
                If n < 11 And bad(rtl) < 400 Then
                    r = ""
                    For i = 0 To n - 1: r = r & Mid$(s, (ord(i) And Not &H40000000) + 1, 1): Next
                    Console.WriteLine rtl & " differs: |" & Code(s) & "|  ours from the left |" & Code(r) & "|  Windows |" & Code(Seen(s)) & "|"
                End If
            End If
        Next
    Next
    Console.WriteLine "done: 6000 strings, differ " & bad(0) & " from the left, " & bad(1) & " from the right"
End Sub
