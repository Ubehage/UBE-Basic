Attribute VB_Name = "Tabs"
Option Explicit
' Where DrawText and TabbedTextOut put the parts of a line with tabs, both reading directions: Windows' and ours.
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
Private Declare Function DrawTextW Lib "user32" (ByVal hDC As LongPtr, ByVal s As LongPtr, ByVal n As Long, ByVal r As LongPtr, ByVal f As Long) As Long
Private Declare Function TabbedTextOutW Lib "user32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal s As LongPtr, ByVal n As Long, ByVal c As Long, ByVal t As LongPtr, ByVal o As Long) As Long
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

' Where each character of S stands in a(): its left side.
Private Function Where(ByVal S As String) As String
    Dim k As Long, x0 As Long, y As Long, x As Long, same As Boolean, ink As Boolean, found As String
    For k = 1 To Len(S)
        If Mid$(S, k, 1) <> vbTab And Mid$(S, k, 1) <> " " Then
        PatBlt mDc, 0, 0, 400, 25, &HFF0062
        TextOutW mDc, 0, 0, StrPtr(Mid$(S, k, 1)), 1
        Call GdiFlush: CopyMemory b(0), mBits, 40000
        found = ""
        For x0 = 0 To 390
            same = True
            For y = 0 To 22: For x = 0 To 7
                If a(y * 1600 + (x + x0) * 4) <> b(y * 1600 + x * 4) Then same = False: Exit For
            Next: If Not same Then Exit For
            Next
            If same Then found = found & "/" & x0
        Next
        Where = Where & " " & Code(Mid$(S, k, 1)) & found
        End If
    Next
End Function

Sub Main()
    Dim h(0 To 9) As Long, r(0 To 3) As Long, st(0 To 3) As Long, i As Long, k As Long, s As String, ex As Long, n As Long, o As Long
    mDc = CreateCompatibleDC(0)
    h(0) = 40: h(1) = 400: h(2) = -25: h(3) = &H200001
    SelectObject mDc, CreateDIBSection(mDc, VarPtr(h(0)), 0, mBits, 0, 0)
    SelectObject mDc, CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 3, 0, StrPtr("Courier New"))
    SetBkMode mDc, 1
    Console.Show
    st(0) = 40: st(1) = 100
    For k = 1 To 4
        s = Choose(k, "Open (1)", "ab" & vbTab & "cde" & vbTab & "x.", ChrW$(&H5E9) & ChrW$(&H5DC) & vbTab & "cd" & vbTab & "1" & ChrW$(&H5DD), vbTab & "ab.")
        Console.WriteLine "== " & Code(s)
        For i = 0 To 5
            n = Choose(i + 1, &H840, &H20840, &H20842, &H842, &H20841, &H20862)
            r(0) = 5: r(1) = 0: r(2) = 325: r(3) = 24
            PatBlt mDc, 0, 0, 400, 25, &HFF0062
            DrawTextW mDc, StrPtr(s), Len(s), VarPtr(r(0)), n
            Call GdiFlush: CopyMemory a(0), mBits, 40000
            Console.WriteLine "DrawText " & Hex$(n) & ":" & Where(s)
        Next
        For i = 0 To 1: For n = 0 To 2: For o = 0 To 20 Step 20
            PatBlt mDc, 0, 0, 400, 25, &HFF0062
            SetTextAlign mDc, i * 256
            ex = TabbedTextOutW(mDc, 20, 0, StrPtr(s), Len(s), n, VarPtr(st(0)), o)
            SetTextAlign mDc, 0
            Call GdiFlush: CopyMemory a(0), mBits, 40000
            Console.WriteLine "Tabbed align " & i * 256 & " stops " & n & " origin " & o & " = " & (ex And 65535) & ":" & Where(s)
        Next: Next: Next
    Next
End Sub
