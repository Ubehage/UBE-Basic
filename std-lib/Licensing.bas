Attribute VB_Name = "Licensing"
' The license key of a component whose project has RequireLicenseKey (compiler/DESIGN.md "License keys"). The library has the key's MD5, not the
' key. A PC on which its controls may be made without the key has that in the registry (Windows: HKEY_CLASSES_ROOT\Licenses, where the .vbl file
' brings it) or in the .vbl file beside the library.
Option Explicit

Private Const CLASS_E_NOTLICENSED As Long = &H80040112

Private mId As String             ' the license's GUID
Private mMark As String           ' the key's MD5, in hexadecimal

' The compiler writes the call into the component's module (ComServer.WriteServer).
Public Sub ServeLicense(ByVal Id As String, ByVal Mark As String)
    mId = Id
    mMark = Mark
    ServeKeys = AddressOf KeyAsk
End Sub

' SysServe asks. What 0: may controls be made here without the key? 1: is Text (a BSTR) the key? 2: Out gets the key, as a BSTR. 0: yes.
Public Function KeyAsk(ByVal What As LongLong, ByVal Text As LongLong, ByVal Out As LongLong) As Long
    Dim key As String
    KeyAsk = CLASS_E_NOTLICENSED
    If What = 1 Then
        If Text = 0 Then Exit Function
        key = Space$(SysStringByteLen(Text) \ 2)
        If key = "" Then Exit Function
        MemCopy StrPtr(key), Text, LenB(key)
        If MarkOf(key) = mMark Then KeyAsk = 0
        Exit Function
    End If
    key = KeyHere()
    If key = "" Then Exit Function
    KeyAsk = 0
    If What = 2 Then MemLongLong(Out) = SysAllocStringByteLen(StrPtr(key), LenB(key))
End Function

Private Function KeyHere() As String
    Dim f As Integer, line As String, name As String, k As Long
    KeyHere = OleLicense(mId)
    If KeyHere <> "" Then If MarkOf(KeyHere) = mMark Then Exit Function
    KeyHere = ""
    On Error GoTo None
    name = SysExePath()
    name = Left$(name, InStrRev(name, ".")) & "vbl"
    ' (there is none: error 53)
    If ProjectHomes Then
        f = FilesOpenNext(name, 1, 0)
    Else
        f = FreeFile
        Open name For Input As #f
    End If
    Do Until EOF(f)
        Line Input #f, line
        k = InStr(1, line, "\Licenses\" & mId & " =", vbTextCompare)
        If k > 0 Then
            line = Trim$(Mid$(line, InStr(k, line, "=") + 1))
            If MarkOf(line) = mMark Then KeyHere = line: Exit Do
        End If
    Loop
    Close #f
None:
End Function

' MD5 of the characters of "UBE key " and Key, two bytes each (the same as ComServer.KeyMark).
Private Function MarkOf(ByVal Key As String) As String
    Dim w() As LongLong, d(0 To 3) As LongLong, a As LongLong, b As LongLong, c As LongLong, e As LongLong, f As LongLong, n As Long, i As Long, k As Long, g As Long, t As Long, p As LongLong, j As Long
    Key = "UBE key " & Key
    n = Len(Key)
    ReDim w(0 To ((n * 2 + 8) \ 64 + 1) * 16 - 1)
    For i = 0 To n
        If i < n Then f = AscW(Mid$(Key, i + 1, 1)) And 65535 Else f = 128
        If (i And 1) = 0 Then w(i \ 2) = f Else w(i \ 2) = w(i \ 2) Or f * 65536
    Next
    w(UBound(w) - 1) = n * 16
    d(0) = &H67452301^: d(1) = &HEFCDAB89^: d(2) = &H98BADCFE^: d(3) = &H10325476^
    For k = 0 To UBound(w) Step 16
        a = d(0): b = d(1): c = d(2): e = d(3)
        For i = 0 To 63
            Select Case i \ 16
            Case 0: f = (b And c) Or (Not b And e): g = i: t = Choose((i And 3) + 1, 7, 12, 17, 22)
            Case 1: f = (e And b) Or (Not e And c): g = (5 * i + 1) And 15: t = Choose((i And 3) + 1, 5, 9, 14, 20)
            Case 2: f = b Xor c Xor e: g = (3 * i + 5) And 15: t = Choose((i And 3) + 1, 4, 11, 16, 23)
            Case Else: f = c Xor (b Or Not e): g = (7 * i) And 15: t = Choose((i And 3) + 1, 6, 10, 15, 21)
            End Select
            f = ((f And &HFFFFFFFF^) + a + CLngLng(Int(Abs(Sin(i + 1)) * 4294967296#)) + w(k + g)) And &HFFFFFFFF^
            a = e: e = c: c = b
            p = 1
            For j = 1 To t: p = p * 2: Next
            b = (b + ((f * p) And &HFFFFFFFF^) + (f * p) \ 4294967296^) And &HFFFFFFFF^
        Next
        d(0) = (d(0) + a) And &HFFFFFFFF^: d(1) = (d(1) + b) And &HFFFFFFFF^: d(2) = (d(2) + c) And &HFFFFFFFF^: d(3) = (d(3) + e) And &HFFFFFFFF^
    Next
    For i = 0 To 15
        MarkOf = MarkOf & Right$("0" & Hex$((d(i \ 4) \ Choose((i And 3) + 1, 1, 256, 65536, 16777216)) And 255), 2)
    Next
End Function
