Attribute VB_Name = "ClipFormats"
' The formats of what goes to other programs and comes from them, by the clipboard or by OLE drag and drop (vb6-lang/23-components.md
' "DataObject", 24-app-and-globals.md "Clipboard"). A format is Windows' number for it (CF_...), or that of a registered name. What the
' system does with them is in each system's Transfers.bas.
Option Explicit

Private mRtf As Long                      ' the registered numbers behind vbCFRTF and vbCFLink
Private mLink As Long

' The number that Windows has for a format of the program: vbCFRTF and vbCFLink are VB's own numbers for formats with a name.
Public Function FormatCode(ByVal Given As Long) As Long
    FormatCode = Given And 65535
    If FormatCode = &HBF01& Then FormatCode = RtfCode()
    If FormatCode = &HBF00& Then FormatCode = LinkCode()
End Function

' And back, as the program knows it.
Public Function FormatGiven(ByVal Code As Long) As Integer
    If Code = mRtf And Code <> 0 Then FormatGiven = vbCFRTF: Exit Function
    If Code = mLink And Code <> 0 Then FormatGiven = vbCFLink: Exit Function
    If Code > 32767 Then FormatGiven = Code - 65536 Else FormatGiven = Code
End Function

Private Function RtfCode() As Long
    If mRtf = 0 Then mRtf = FormatNamed("Rich Text Format")
    RtfCode = mRtf
End Function

Private Function LinkCode() As Long
    If mLink = 0 Then mLink = FormatNamed("Link")
    LinkCode = mLink
End Function

' The system knows this format, or a program registered it.
Public Function IsFormat(ByVal Code As Long) As Boolean
    If Code >= 49152 Then IsFormat = HasName(Code) Else IsFormat = Code > 0
End Function

' A String for the program.
Public Function IsTextFormat(ByVal Code As Long) As Boolean
    If Code = 1 Then IsTextFormat = True Else If Code >= 49152 Then IsTextFormat = (Code = RtfCode() Or Code = LinkCode())
End Function

' A picture for the program.
Public Function IsPictureFormat(ByVal Code As Long) As Boolean
    IsPictureFormat = (Code = 2 Or Code = 8 Or Code = 3 Or Code = 14)
End Function

' What the program gives for a format, as it is kept: a String, a picture or bytes. Code 0 becomes the format that fits. Errors: 460
' for a format that there is not, 461 for a value of another kind, 675 when the format takes only bytes.
Public Function Fitting(ByVal Value As Variant, ByRef Code As Long) As Variant
    Dim p As StdPicture, k As Long, b() As Byte
    If IsObject(Value) Then
        If Value Is Nothing Then FormError 461
        If Not TypeOf Value Is StdPicture Then FormError 461
        Set p = Value
        k = Choose(p.Type + 2, 0, 0, 8, 3, 0, 14)
        If k = 0 Then FormError 461
        If Code = 0 Then Code = k
        If Not IsFormat(Code) Then FormError 460
        If Code <> k Then If Code <> 2 Or k <> 8 Then FormError 461
        Set Fitting = p.Still()
        Exit Function
    End If
    If Code = 0 Then Code = 1
    If Not IsFormat(Code) Then FormError 460
    If IsPictureFormat(Code) Or Code = 9 Or Code = 15 Then FormError 461
    If VarType(Value) = vbArray + vbByte Then
        b = Value
        If IsTextFormat(Code) Then Fitting = UpToNul(StrConv(b, vbUnicode)) Else Fitting = b
    ElseIf IsArray(Value) Then
        FormError 461
    ElseIf IsTextFormat(Code) Then
        Fitting = CStr(Value)
    Else
        FormError 675
    End If
End Function

' (a text ends at the first zero character)
Public Function UpToNul(ByVal Text As String) As String
    Dim i As LongLong
    i = InStr(Text, vbNullChar)
    If i > 0 Then UpToNul = Strings.Left$(Text, i - 1) Else UpToNul = Text
End Function

' ---------------------------------------------------------------- pictures

' A bitmap in memory (BITMAPINFO and pixels).
Public Function DibOf(ByVal P As LongLong, ByVal N As LongLong) As StdPicture
    Dim b() As Byte
    If Not DibFile(P, N, b) Then FormError 481
    Set DibOf = PictureOf(VarPtr(b(0)), N + 14, 0, 0, 0)
End Function

' It becomes a file of one. False when it is not a good one.
Public Function DibFile(ByVal P As LongLong, ByVal N As LongLong, Bytes() As Byte) As Boolean
    Dim at As LongLong, bits As Long, colors As Long, f As LongLong
    If N < 40 Then Exit Function
    at = MemLong(P)
    If at = 12 Then
        bits = MemInteger(P + 10)
        If bits <= 8 Then at = at + 3 * 2 ^ bits
    Else
        bits = MemInteger(P + 14)
        colors = MemLong(P + 32)
        If colors = 0 And bits <= 8 Then colors = 2 ^ bits
        If at = 40 And MemLong(P + 16) = 3 Then at = at + 12                 ' BI_BITFIELDS: three masks
        at = at + colors * 4^
    End If
    If at < 12 Or at > N Then Exit Function
    ReDim Bytes(0 To N + 13)
    f = VarPtr(Bytes(0))
    MemInteger(f) = &H4D42
    MemLong(f + 2) = N + 14
    MemLong(f + 10) = at + 14
    MemCopy f + 14, P, N
    DibFile = True
End Function

' The N bytes of a metafile without a size get the header with one: W and H, in hundredths of a millimeter (0: not known).
Public Function MetaWithSize(ByVal P As LongLong, ByVal N As Long, ByVal W As Double, ByVal H As Double) As StdPicture
    Dim b() As Byte, i As Long, sum As Long, inch As Long
    If W < 1 Or H < 1 Then W = 5000: H = 5000
    inch = 2540
    Do While W > 32000 Or H > 32000: W = W / 2: H = H / 2: inch = inch \ 2: Loop
    ReDim b(0 To N + 21)
    MemLong(VarPtr(b(0))) = &H9AC6CDD7
    MemInteger(VarPtr(b(0)) + 10) = Int(W + 0.5): MemInteger(VarPtr(b(0)) + 12) = Int(H + 0.5)
    MemInteger(VarPtr(b(0)) + 14) = inch
    For i = 0 To 18 Step 2: sum = sum Xor (MemInteger(VarPtr(b(0)) + i) And 65535): Next
    MemInteger(VarPtr(b(0)) + 20) = IIf(sum > 32767, sum - 65536, sum)
    MemCopy VarPtr(b(22)), P, N
    Set MetaWithSize = PictureOf(VarPtr(b(0)), N + 22, 0, 0, 0)
End Function
