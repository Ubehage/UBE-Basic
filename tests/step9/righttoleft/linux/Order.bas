Attribute VB_Name = "Order"
Option Explicit
' Order n: every text of up to n of the characters alef, a, 1, ( ) and ! in both reading directions, as Windows' TextOut shows it and in the order of
' FontText.OrderOf. order.txt gets those that differ: direction|text|Windows|ours (Hebrew letters as capitals).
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
Private mKeys(0 To 63) As Long, mChars(0 To 63) As Long, mCount As Long

Private Function CellKey(ByVal K As Long) As Long
    Dim y As Long, x As Long, h As Long
    For y = 0 To 24
        For x = 5 + K * 8 To 12 + K * 8
            h = ((h And &HFFFFFF) * 31 + IIf(a(y * 1600 + x * 4) <> 0, y * 8 + x - K * 8, 0)) And &H3FFFFFFF
        Next
    Next
    CellKey = h
End Function

Private Sub Draw(ByVal S As String, ByVal Align As Long)
    PatBlt mDc, 0, 0, 400, 25, &HFF0062
    SetTextAlign mDc, Align
    TextOutW mDc, 5, 2, StrPtr(S), Len(S)
    Call GdiFlush: CopyMemory a(0), mBits, 40000
End Sub

Private Sub One(ByVal S As String, ByVal F As Long)
    Dim rtl As Long, k As Long, i As Long, h As Long, r As String, o As String, ord(0 To 99) As Long, c As Long
    For rtl = 0 To 1
        Draw S, rtl * 256
        r = ""
        For k = 0 To Len(S) - 1
            h = CellKey(k)
            For i = 0 To mCount - 1
                If mKeys(i) = h Then Exit For
            Next
            If i < mCount Then r = r & ChrW$(mChars(i)) Else r = r & "?"
        Next
        OrderOf StrPtr(S), Len(S), rtl = 1, VarPtr(ord(0))
        o = ""
        For i = 0 To Len(S) - 1
            c = AscW(Mid$(S, (ord(i) And Not &H40000000) + 1, 1))
            If ord(i) >= &H40000000 Then c = Mirror(c)
            o = o & ChrW$(c)
        Next
        If o <> r Then Print #F, rtl & "|" & Code(S) & "|" & Code(r) & "|" & Code(o)
    Next
End Sub

Sub Main()
    Dim h(0 To 9) As Long, n As Long, t As Long, s As String, i As Long, k As Long, all As Long, f As Long, longest As Long
    Console.Show
    mDc = CreateCompatibleDC(0)
    h(0) = 40: h(1) = 400: h(2) = -25: h(3) = &H200001
    SelectObject mDc, CreateDIBSection(mDc, VarPtr(h(0)), 0, mBits, 0, 0)
    SelectObject mDc, CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 3, 0, StrPtr("Courier New"))
    SetBkMode mDc, 1
    For i = 33 To 122
        If i < 65 Or i > 90 Then
            If i <= 41 Or (i >= 48 And i < 58) Or i > 96 And i < 108 Then Draw ChrW$(i), 0: mKeys(mCount) = CellKey(0): mChars(mCount) = i: mCount = mCount + 1
        End If
    Next
    For i = 0 To 9: Draw ChrW$(&H5D0 + i), 0: mKeys(mCount) = CellKey(0): mChars(mCount) = &H5D0 + i: mCount = mCount + 1: Next
    longest = Val(Command$)
    f = FreeFile
    Open "order.txt" For Output As #f
    For n = 1 To longest
        all = 6 ^ n
        For t = 0 To all - 1
            k = t: s = ""
            For i = 1 To n
                Select Case k Mod 6
                Case 0: s = s & ChrW$(&H5D0 + i)
                Case 1: s = s & Chr$(96 + i)
                Case 2: s = s & Chr$(48 + i)
                Case 3: s = s & "("
                Case 4: s = s & ")"
                Case 5: s = s & "!"
                End Select
                k = k \ 6
            Next
            One s, f
        Next
    Next
    Close #f
    Console.WriteLine "done"
End Sub
