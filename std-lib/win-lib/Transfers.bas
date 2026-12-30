Attribute VB_Name = "Transfers"
' Values for other programs and from them, as Windows passes them on: what the clipboard and OLE drag and drop share. The formats are in
' ClipFormats.bas; lin-lib has a module with the same purpose.
Option Explicit

Private Declare Function RegisterClipboardFormatW Lib "user32" (ByVal lpszFormat As LongPtr) As Long
Private Declare Function GetClipboardFormatNameW Lib "user32" (ByVal uFormat As Long, ByVal lpszFormatName As LongPtr, ByVal cchMaxCount As Long) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function GlobalSize Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function CreateDIBitmap Lib "gdi32" (ByVal hDC As LongPtr, ByVal pbmih As LongPtr, ByVal flInit As Long, ByVal pjBits As LongPtr, _
    ByVal pbmi As LongPtr, ByVal iUsage As Long) As LongPtr
Private Declare Function GetDIBits Lib "gdi32" (ByVal hDC As LongPtr, ByVal hbm As LongPtr, ByVal nStart As Long, ByVal cLines As Long, _
    ByVal lpvBits As LongPtr, ByVal lpbmi As LongPtr, ByVal usage As Long) As Long
Private Declare Function GetObjectW Lib "gdi32" (ByVal h As LongPtr, ByVal c As Long, ByVal pv As LongPtr) As Long
Private Declare Function GetMetaFileBitsEx Lib "gdi32" (ByVal hMF As LongPtr, ByVal cbBuffer As Long, ByVal lpData As LongPtr) As Long
Private Declare Function GetEnhMetaFileBits Lib "gdi32" (ByVal hEMF As LongPtr, ByVal nSize As Long, ByVal lpData As LongPtr) As Long
Private Declare Function DragQueryFileW Lib "shell32" (ByVal hDrop As LongPtr, ByVal iFile As Long, ByVal lpszFile As LongPtr, ByVal cch As Long) As Long

Private mPng As Long                      ' the number of the format "PNG"

' ---------------------------------------------------------------- formats with a name

Public Function FormatNamed(ByVal Name As String) As Long
    FormatNamed = RegisterClipboardFormatW(StrPtr(Name))
End Function

' A program registered this number.
Public Function HasName(ByVal Code As Long) As Boolean
    Dim s(0 To 255) As Integer
    HasName = GetClipboardFormatNameW(Code, VarPtr(s(0)), 256) > 0
End Function

' "PNG": a PNG file. Browsers, Office and programs for pictures pass on one with opacity this way, beside a plain bitmap (vb6-lang/
' 24-app-and-globals.md "Clipboard.GetData, Clipboard.SetData"). It is no format of its own for the program: it belongs to the bitmap.
Public Function PngCode() As Long
    If mPng = 0 Then mPng = FormatNamed("PNG")
    PngCode = mPng
End Function

' ---------------------------------------------------------------- for the system

' The kind of thing that holds a format: TYMED_HGLOBAL, TYMED_GDI, TYMED_MFPICT, TYMED_ENHMF.
Public Function HolderOf(ByVal Code As Long) As Long
    Select Case Code
    Case 2: HolderOf = 16
    Case 3: HolderOf = 32
    Case 14: HolderOf = 64
    Case Else: HolderOf = 1
    End Select
End Function

' A new handle with Value (as Fitting gives it) in a format; whoever gets it gives it back. 0 when there is no memory,
' and for a picture as PNG when nothing shows through it.
Public Function HandleOf(ByVal Value As Variant, ByVal Code As Long) As LongLong
    Dim b() As Byte, p As StdPicture, dc As LongLong, h(0 To 2) As LongLong, t As String, n As LongLong
    If IsObject(Value) Then
        Set p = Value
        Select Case Code
        Case 2, 8
            p.SolidDib b
            If Code = 8 Then HandleOf = GlobalOf(VarPtr(b(0)), UBound(b) + 1): Exit Function
            dc = Win32.GetDC(0)
            HandleOf = CreateDIBitmap(dc, VarPtr(b(0)), 4, VarPtr(b(40)), VarPtr(b(0)), 0)               ' CBM_INIT
            Win32.ReleaseDC 0, dc
        Case 14
            p.FileBytes b
            HandleOf = Win32.SetEnhMetaFileBits(UBound(b) + 1, VarPtr(b(0)))
        Case 3
            p.FileBytes b                                                    ' METAFILEPICT: MM_ANISOTROPIC, its size, the metafile
            h(0) = 8 Or CLngLng(p.Width) * 4294967296^
            h(1) = p.Height
            h(2) = Win32.SetMetaFileBitsEx(UBound(b) - 21, VarPtr(b(22)))
            HandleOf = GlobalOf(VarPtr(h(0)), 24)
        Case PngCode()
            dc = p.ClearPng(n)
            If dc = 0 Then Exit Function
            HandleOf = GlobalOf(dc, n)
            MemFree dc
        End Select
    ElseIf VarType(Value) = vbString Then
        t = Value
        If Code = 13 Then HandleOf = GlobalOf(StrPtr(t & vbNullChar), LenB(t) + 2): Exit Function
        b = StrConv(t & vbNullChar, vbFromUnicode)
        HandleOf = GlobalOf(VarPtr(b(0)), UBound(b) + 1)
    Else
        b = Value
        If UBound(b) >= LBound(b) Then HandleOf = GlobalOf(VarPtr(b(LBound(b))), UBound(b) - LBound(b) + 1^) Else HandleOf = GlobalOf(0, 0)
    End If
End Function

' A picture that nothing shows through, as a PNG file.
Public Function SolidPng(ByVal P As StdPicture) As LongLong
    Dim b() As Byte, w As LongLong, h As LongLong, i As LongLong, at As LongLong, made As LongLong, n As LongLong
    p.SolidDib b
    at = VarPtr(b(0))
    w = MemLong(at + 4): h = MemLong(at + 8)
    at = at + 40
    For i = 0 To w * h - 1: MemLong(at + i * 3) = MemLong(at + i * 4): Next  ' (24 bits a pixel, in the same place)
    made = EncodePng(at + (h - 1) * w * 3, w, h, 3, -w * 3, n)
    SolidPng = GlobalOf(made, n)
    MemFree made
End Function

' The names of files as the system passes them on (DROPFILES).
Public Function FilesHandle(Names() As String, ByVal Count As Long) As LongLong
    Dim h(0 To 4) As Long, s As String, i As Long, b() As Byte
    For i = 0 To Count - 1: s = s & Names(i) & vbNullChar: Next
    s = s & vbNullChar
    h(0) = 20: h(4) = 1                                                      ' where they begin; Unicode
    ReDim b(0 To 19 + LenB(s))
    MemCopy VarPtr(b(0)), VarPtr(h(0)), 20
    MemCopy VarPtr(b(20)), StrPtr(s), LenB(s)
    FilesHandle = GlobalOf(VarPtr(b(0)), 20 + LenB(s))
End Function

Private Function GlobalOf(ByVal P As LongLong, ByVal N As LongLong) As LongLong
    Dim q As LongLong
    GlobalOf = GlobalAlloc(66, IIf(N = 0, 1^, N))                            ' GMEM_MOVEABLE, GMEM_ZEROINIT
    If GlobalOf = 0 Or N = 0 Then Exit Function
    q = GlobalLock(GlobalOf)
    MemCopy q, P, N
    GlobalUnlock GlobalOf
End Function

' ---------------------------------------------------------------- from the system

' What a handle of the system holds, as the program gets it; the handle stays the owner's.
Public Function ValueOf(ByVal Handle As LongLong, ByVal Code As Long) As Variant
    Dim p As LongLong, n As LongLong, b() As Byte
    If Code = 2 Then Set ValueOf = BitmapOf(Handle): Exit Function
    If Code = 14 Then Set ValueOf = EnhancedOf(Handle): Exit Function
    p = GlobalLock(Handle): n = GlobalSize(Handle)
    If p = 0 Then FormError 461
    On Error GoTo Failed
    Select Case Code
    Case 8: Set ValueOf = DibOf(p, n)
    Case 3: Set ValueOf = MetaOf(p)
    Case PngCode(): Set ValueOf = PictureOf(p, n, 0, 0, 0)
    Case Else
        ReDim b(1 To n)
        MemCopy VarPtr(b(1)), p, n
        If IsTextFormat(Code) Then ValueOf = UpToNul(StrConv(b, vbUnicode)) Else ValueOf = b
    End Select
    GlobalUnlock Handle
    Exit Function
Failed:
    GlobalUnlock Handle
    Err.Raise Err.Number, , Err.Description
End Function

' The Unicode text (CF_UNICODETEXT) at a handle.
Public Function TextOf(ByVal Handle As LongLong) As String
    Dim p As LongLong, n As LongLong, k As LongLong, s As LongLong
    p = GlobalLock(Handle): n = GlobalSize(Handle) \ 2
    If p = 0 Then FormError 461
    Do While k < n
        If MemInteger(p + k * 2) = 0 Then Exit Do
        k = k + 1
    Loop
    If k > 0 Then
        s = StrAlloc(k * 2)
        MemCopy s, p, k * 2
        TextOf = StrTake(s)
    End If
    GlobalUnlock Handle
End Function

' The names of files at a handle (CF_HDROP); how many.
Public Function FilesOf(ByVal Handle As LongLong, Names() As String) As Long
    Dim i As Long, k As Long, s As LongLong
    FilesOf = DragQueryFileW(Handle, -1, 0, 0)
    If FilesOf <= 0 Then FilesOf = 0: Exit Function
    ReDim Names(0 To FilesOf - 1)
    For i = 0 To FilesOf - 1
        k = DragQueryFileW(Handle, i, 0, 0)
        If k > 0 Then
            s = StrAlloc(k * 2^)
            DragQueryFileW Handle, i, s, k + 1
            Names(i) = StrTake(s)
        End If
    Next
End Function

Private Function BitmapOf(ByVal Handle As LongLong) As StdPicture
    Dim m(0 To 7) As Long, h(0 To 9) As Long, b() As Byte, n As LongLong, dc As LongLong, k As Long, w As Long, high As Long
    If GetObjectW(Handle, 32, VarPtr(m(0))) = 0 Then FormError 481
    w = m(1): high = Abs(m(2))
    n = ((w * 24^ + 31) \ 32) * 4 * high
    If n <= 0 Then FormError 481
    ReDim b(0 To n + 39)
    h(0) = 40: h(1) = w: h(2) = high: h(3) = &H180001                        ' a plane, 24 bits
    MemCopy VarPtr(b(0)), VarPtr(h(0)), 40
    dc = Win32.GetDC(0)
    k = GetDIBits(dc, Handle, 0, high, VarPtr(b(40)), VarPtr(b(0)), 0)
    Win32.ReleaseDC 0, dc
    If k = 0 Then FormError 481
    Set BitmapOf = DibOf(VarPtr(b(0)), n + 40)
End Function

Private Function EnhancedOf(ByVal Handle As LongLong) As StdPicture
    Dim b() As Byte, n As Long
    n = GetEnhMetaFileBits(Handle, 0, 0)
    If n <= 0 Then FormError 481
    ReDim b(0 To n - 1)
    GetEnhMetaFileBits Handle, n, VarPtr(b(0))
    Set EnhancedOf = PictureOf(VarPtr(b(0)), n, 0, 0, 0)
End Function

' A METAFILEPICT: how it is measured, its size, the metafile.
Private Function MetaOf(ByVal P As LongLong) As StdPicture
    Dim b() As Byte, n As Long, unit As Double
    unit = Choose(MemLong(P) And 15, 2540 / 96, 10, 1, 25.4, 2.54, 2540 / 1440, 1, 1)
    n = GetMetaFileBitsEx(MemLongLong(P + 16), 0, 0)
    If n <= 0 Then FormError 481
    ReDim b(0 To n - 1)
    GetMetaFileBitsEx MemLongLong(P + 16), n, VarPtr(b(0))
    Set MetaOf = MetaWithSize(VarPtr(b(0)), n, Abs(MemLong(P + 4)) * unit, Abs(MemLong(P + 8)) * unit)
End Function
