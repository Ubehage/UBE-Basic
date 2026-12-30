VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PropertyBag"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Values by name, that become bytes and are made of them again (vb6-lang/23-components.md "PropertyBag": the bytes are VB6's).
Option Explicit

Private Const MAGIC As Long = &HB293&

Private mNames() As String        ' in Lowered letters
Private mValues() As Variant
Private mCount As Long
Private mFor As String            ' the CLSID of the object whose properties these are, in an ActiveX control's (KeepObject)

' As VB6 writes names: only A to Z become small.
Private Function Lowered(ByVal Name As String) As String
    Dim i As Long, ch As Long
    For i = 1 To Len(Name)
        ch = AscW(Mid$(Name, i, 1))
        If ch >= 65 And ch <= 90 Then Mid$(Name, i, 1) = ChrW$(ch + 32)
    Next
    Lowered = Name
End Function

' The first entry of that name, or -1.
Private Function Find(ByVal Name As String) As Long
    Dim i As Long
    Name = Lowered(Name)
    Find = -1
    For i = 0 To mCount - 1
        If mNames(i) = Name Then Find = i: Exit Function
    Next
End Function

Friend Sub Keep(ByVal Name As String, ByVal Value As Variant)
    If mCount = 0 Then
        ReDim mNames(0 To 7): ReDim mValues(0 To 7)
    ElseIf mCount > UBound(mNames) Then
        ReDim Preserve mNames(0 To mCount * 2): ReDim Preserve mValues(0 To mCount * 2)
    End If
    mNames(mCount) = Lowered(Name)
    If IsObject(Value) Then Set mValues(mCount) = Value Else mValues(mCount) = Value
    mCount = mCount + 1
End Sub

' ---- what a .frm says of an ActiveX control: a font and other objects among its properties, and the value of one (False: there is none)
Friend Function KeepFont(ByVal Name As String) As StdFont
    Set KeepFont = New StdFont
    Keep Name, KeepFont
End Function

Friend Function KeepObject(ByVal Name As String, ByVal Clsid As String) As PropertyBag
    Set KeepObject = New PropertyBag
    KeepObject.IsFor = Clsid
    Keep Name, KeepObject
End Function

Friend Property Get IsFor() As String
    IsFor = mFor
End Property

Friend Property Let IsFor(ByVal NewFor As String)
    mFor = NewFor
End Property

Friend Function Raw(ByVal Name As String, ByRef Value As Variant) As Boolean
    Dim i As Long
    i = Find(Name)
    If i < 0 Then Exit Function
    Raw = True
    If IsObject(mValues(i)) Then Set Value = mValues(i) Else Value = mValues(i)
End Function

' (An object comes back as another one with the same properties.)
Public Function ReadProperty(ByVal Name As String, Optional ByVal DefaultValue As Variant) As Variant
    Dim i As Long
    If Name = "" Then RaiseNumber 5
    i = Find(Name)
    If i < 0 Then
        If IsMissing(DefaultValue) Then Err.Raise 327, , "Data value named '" & Name & "' not found"
        If IsObject(DefaultValue) Then Set ReadProperty = DefaultValue Else ReadProperty = DefaultValue
    ElseIf IsObject(mValues(i)) Then
        If mValues(i) Is Nothing Then Set ReadProperty = Nothing: Exit Function
        If TypeOf mValues(i) Is KeptObject Then Set ReadProperty = KeptBack(mValues(i)) Else Set ReadProperty = CopyOf(mValues(i))
    Else
        ReadProperty = mValues(i)
    End If
End Function

' A value that is the same as DefaultValue is not written.
Public Sub WriteProperty(ByVal Name As String, ByVal Value As Variant, Optional ByVal DefaultValue As Variant)
    If Name = "" Then RaiseNumber 5
    If Not IsMissing(DefaultValue) Then If IsSame(Value, DefaultValue) Then Exit Sub
    If IsObject(Value) Then
        If Value Is Nothing Then Keep Name, Nothing Else Keep Name, CopyOf(Value)
        Exit Sub
    End If
    If IsArray(Value) Then If VarType(Value) <> vbArray + vbByte Then Err.Raise 328, , "Illegal parameter.  Can't write arrays"
    Keep Name, Value
End Sub

Friend Function IsSame(ByRef A As Variant, ByRef B As Variant) As Boolean
    If IsArray(A) Or IsArray(B) Or IsNull(A) Or IsNull(B) Then Exit Function
    If IsObject(A) Or IsObject(B) Then
        If IsObject(A) And IsObject(B) Then IsSame = (A Is B)
        Exit Function
    End If
    On Error GoTo Other
    If VarType(A) = vbString Or VarType(B) = vbString Then IsSame = (CStr(A) = CStr(B)) Else IsSame = (A = B)
Other:
End Function

Private Function CopyOf(ByRef Value As Variant) As Object
    Dim f As StdFont, o As StdFont
    If Value Is Nothing Then Exit Function
    If TypeOf Value Is StdFont Then
        Set f = New StdFont
        Set o = Value
        f.Take o
        Set CopyOf = f
    ElseIf TypeOf Value Is StdPicture Then
        Set CopyOf = Value
    Else
        Set CopyOf = KeptOf(Value)
        If CopyOf Is Nothing Then Err.Raise 330, , "Illegal parameter.  Can't write object because it does not support persistence."
    End If
End Function

' ---------------------------------------------------------------- the bytes: a header (93 B2 00 00, the length), then for each entry its type,
' the length of its name, the name's hash, how far the next one is, the name, the value, zeros up to a multiple of 4.

Private Function HashOf(ByVal Name As String) As Long
    Dim h As LongLong, i As Long
    For i = 1 To Len(Name)
        h = ((h * 8192) Or (h \ 524288)) And &HFFFFFFFF^
        h = h Xor (AscW(Mid$(Name, i, 1)) And 65535)
    Next
    HashOf = MemLong(VarPtr(h))
End Function

' N zero bytes at the end of B, whose first Used bytes count.
Private Sub Room(B() As Byte, ByRef Used As Long, ByVal N As Long)
    If Used + N > UBound(B) + 1 Then ReDim Preserve B(0 To (Used + N) * 2)
    Used = Used + N
End Sub

Private Sub PutLong(B() As Byte, ByVal At As Long, ByVal Value As Long)
    MemLong(VarPtr(B(0)) + At) = Value
End Sub

Public Property Get Contents() As Variant
    Dim b() As Byte, n As Long, i As Long, at As Long, first As Long, last As Long
    If mCount = 0 Then
        b = ""
        Contents = b
        Exit Property
    End If
    ReDim b(0 To 255)
    Room b, n, 8
    PutLong b, 0, MAGIC
    first = n
    For i = 0 To mCount - 1
        at = n
        If i > 0 Then PutLong b, last + 8, at - last
        last = at
        Room b, n, 12 + LenB(mNames(i))
        MemInteger(VarPtr(b(at)) + 2) = Len(mNames(i))
        PutLong b, at + 4, HashOf(mNames(i))
        MemCopy VarPtr(b(at)) + 12, StrPtr(mNames(i)), LenB(mNames(i))
        PutValue b, n, at, mValues(i)
        Room b, n, (4 - n Mod 4) Mod 4
    Next
    PutLong b, last + 8, first - last
    PutLong b, 4, n
    ReDim Preserve b(0 To n - 1)
    Contents = b
End Property

Private Sub PutValue(B() As Byte, ByRef N As Long, ByVal At As Long, ByRef Value As Variant)
    Dim t As Long, k As Long, s As String, d() As Byte, v As LongLong, code As Long
    v = VarPtr(Value)
    k = N
    t = VarType(Value)
    If IsObject(Value) Then t = vbObject
    If t = vbArray + vbByte Then t = &H2011
    MemInteger(VarPtr(B(At))) = t
    Select Case t
    Case vbInteger, vbBoolean: Room B, N, 2: MemInteger(VarPtr(B(k))) = CInt(Value)
    Case vbByte: Room B, N, 1: B(k) = Value
    Case vbLong: Room B, N, 4: PutLong B, k, Value
    Case vbSingle: Room B, N, 4: MemCopy VarPtr(B(k)), v + 8, 4
    Case vbDouble, vbCurrency, vbDate, vbLongLong: Room B, N, 8: MemCopy VarPtr(B(k)), v + 8, 8
    Case vbError
        Room B, N, 4
        code = CLng(Value)
        If code >= 0 And code <= 65535 Then code = code Or &H800A0000
        PutLong B, k, code
    Case vbDecimal
        Room B, N, 16
        MemCopy VarPtr(B(k)), v, 16
        MemInteger(VarPtr(B(k))) = 14
    Case vbString
        s = Value
        Room B, N, 4 + LenB(s)
        PutLong B, k, Len(s)
        MemCopy VarPtr(B(k)) + 4, StrPtr(s), LenB(s)
    Case &H2011
        d = Value
        Room B, N, 10 + UBound(d) - LBound(d) + 1
        MemInteger(VarPtr(B(k))) = 1
        PutLong B, k + 2, UBound(d) - LBound(d) + 1
        PutLong B, k + 6, LBound(d)
        If UBound(d) >= LBound(d) Then MemCopy VarPtr(B(k)) + 10, VarPtr(d(LBound(d))), UBound(d) - LBound(d) + 1
    Case vbObject: PutObject B, N, Value
    End Select
End Sub

' The class's number (CLSID), then what the object writes of itself. (Nothing: a number of zeros.)
Private Sub PutObject(B() As Byte, ByRef N As Long, ByRef Value As Variant)
    Dim f As StdFont, p As StdPicture, k As Long, s As String, i As Long, d() As Byte, o As KeptObject
    k = N
    Room B, N, 16
    If Value Is Nothing Then Exit Sub
    If TypeOf Value Is KeptObject Then
        Set o = Value
        MemLongLong(VarPtr(B(k))) = o.Lo: MemLongLong(VarPtr(B(k)) + 8) = o.Hi
        d = o.Data
        k = N
        Room B, N, UBound(d) + 1
        If UBound(d) >= 0 Then MemCopy VarPtr(B(k)), VarPtr(d(0)), UBound(d) + 1
        Exit Sub
    End If
    PutLong B, k, IIf(TypeOf Value Is StdFont, &HBE35203, &HBE35204)
    PutLong B, k + 4, &H11CE8F91: PutLong B, k + 8, &HAA00E39D: PutLong B, k + 12, &H51B84B00
    k = N
    If TypeOf Value Is StdFont Then
        Set f = Value
        s = f.Name
        Room B, N, 11 + Len(s)
        B(k) = 1
        MemInteger(VarPtr(B(k)) + 1) = f.Charset
        B(k + 3) = -2 * f.Italic - 4 * f.Underline - 8 * f.Strikethrough
        MemInteger(VarPtr(B(k)) + 4) = f.Weight
        PutLong B, k + 6, Int(f.Asked * 10000 + 0.5)
        B(k + 10) = Len(s)
        For i = 1 To Len(s): B(k + 10 + i) = Asc(Mid$(s, i, 1)): Next
    Else
        Set p = Value
        If p.IsEmpty Then d = "" Else p.FileBytes d
        Room B, N, 8 + UBound(d) + 1
        PutLong B, k, &H746C
        PutLong B, k + 4, UBound(d) + 1
        If UBound(d) >= 0 Then MemCopy VarPtr(B(k)) + 8, VarPtr(d(0)), UBound(d) + 1
    End If
End Sub

' All of it is what the bytes say; error 13 for another thing than bytes, 5 for bytes that are no such contents, and it is empty then.
Public Property Let Contents(ByVal NewContents As Variant)
    Dim b() As Byte, n As Long, at As Long, chars As Long, nm As String, value As Variant, k As Long, limit As LongLong
    If VarType(NewContents) <> vbArray + vbByte Then RaiseNumber 13
    b = NewContents
    nm = b
    If LenB(nm) = 0 Then RaiseNumber 13
    mCount = 0
    n = UBound(b) - LBound(b) + 1
    If LBound(b) <> 0 Or n < 8 Then RaiseNumber 5
    If MemLong(VarPtr(b(0))) <> MAGIC Or MemLong(VarPtr(b(0)) + 4) <> n Then RaiseNumber 5
    at = 8
    Do While at < n
        If at + 12 > n Then Bad
        chars = MemInteger(VarPtr(b(at)) + 2) And 65535
        k = at + 12 + 2 * chars
        If k > n Then Bad
        nm = Space$(chars)
        MemCopy StrPtr(nm), VarPtr(b(at)) + 12, 2 * chars
        value = Empty
        limit = MemLong(VarPtr(b(at)) + 8)
        If limit > 0 Then limit = at + limit Else limit = n
        TakeValue b, k, n, MemInteger(VarPtr(b(at))) And 65535, limit, value
        ' (a name whose hash is wrong is not found)
        If MemLong(VarPtr(b(at)) + 4) = HashOf(nm) Then Keep nm, value
        at = k + (4 - k Mod 4) Mod 4
    Loop
End Property

Private Sub Bad()
    mCount = 0
    RaiseNumber 5
End Sub

' The next Size bytes, which begin at At, belong to it.
Private Sub Take(ByRef At As Long, ByVal N As Long, ByVal Size As LongLong)
    If Size < 0 Or At + Size > N Then Bad
    At = At + Size
End Sub

Private Sub TakeValue(B() As Byte, ByRef At As Long, ByVal N As Long, ByVal Kind As Long, ByVal Limit As LongLong, ByRef Value As Variant)
    Dim p As LongLong, k As Long, s As String, d() As Byte, count As LongLong, low As Long
    k = At
    If k < N Then p = VarPtr(B(k))
    Select Case Kind
    Case vbEmpty
    Case vbNull: Value = Null
    Case vbInteger: Take At, N, 2: Value = MemInteger(p)
    Case vbBoolean: Take At, N, 2: Value = CBool(MemInteger(p))
    Case vbByte: Take At, N, 1: Value = B(k)
    Case vbLong: Take At, N, 4: Value = MemLong(p)
    Case vbSingle: Take At, N, 4: Value = CSng(0): MemCopy VarPtr(Value) + 8, p, 4
    Case vbDouble: Take At, N, 8: Value = 0#: MemCopy VarPtr(Value) + 8, p, 8
    Case vbCurrency: Take At, N, 8: Value = 0@: MemCopy VarPtr(Value) + 8, p, 8
    Case vbDate: Take At, N, 8: Value = CDate(0): MemCopy VarPtr(Value) + 8, p, 8
    Case vbLongLong: Take At, N, 8: Value = MemLongLong(p)
    Case vbError
        Take At, N, 4
        low = MemLong(p)
        If (low And &HFFFF0000) = &H800A0000 Then low = low And 65535
        Value = CVErr(low)
    Case vbDecimal: Take At, N, 16: Value = CDec(0): MemCopy VarPtr(Value) + 2, p + 2, 14
    Case vbString
        Take At, N, 4
        count = MemLong(p)
        Take At, N, count * 2
        s = Space$(count)
        If count > 0 Then MemCopy StrPtr(s), p + 4, count * 2
        Value = s
    Case &H2011
        Take At, N, 10
        count = MemLong(p + 2): low = MemLong(p + 6)
        If MemInteger(p) <> 1 Then Bad
        Take At, N, count
        If count = 0 Then
            d = ""
        Else
            ReDim d(low To low + count - 1)
            MemCopy VarPtr(d(low)), p + 10, count
        End If
        Value = d
    Case vbObject: Set Value = TakeObject(B, At, N, Limit)
    Case Else: Bad
    End Select
End Sub

' (Limit: where the next entry begins. Only the object itself knows how many of the bytes before that are its own.)
Private Function TakeObject(B() As Byte, ByRef At As Long, ByVal N As Long, ByVal Limit As LongLong) As Object
    Dim p As LongLong, f As StdFont, i As Long, s As String, k As Long, size As Long, o As KeptObject, d() As Byte
    p = VarPtr(B(0)) + At
    k = At
    Take At, N, 16
    If MemLongLong(p) = 0 And MemLongLong(p + 8) = 0 Then Exit Function
    If MemLong(p + 4) <> &H11CE8F91 Or MemLong(p + 8) <> &HAA00E39D Or MemLong(p + 12) <> &H51B84B00 Or _
        (MemLong(p) <> &HBE35203 And MemLong(p) <> &HBE35204) Then
        Take At, N, Limit - At
        Set o = New KeptObject
        o.Lo = MemLongLong(p): o.Hi = MemLongLong(p + 8)
        d = ""
        If At > k + 16 Then ReDim d(0 To At - k - 17): MemCopy VarPtr(d(0)), p + 16, At - k - 16
        o.Data = d
        Set TakeObject = o
    ElseIf MemLong(p) = &HBE35203 Then
        Take At, N, 11
        Take At, N, B(k + 26)
        Set f = New StdFont
        For i = 1 To B(k + 26): s = s & Chr$(B(k + 26 + i)): Next
        f.Name = s
        f.Charset = MemInteger(p + 17)
        f.Italic = (B(k + 19) And 2) <> 0: f.Underline = (B(k + 19) And 4) <> 0: f.Strikethrough = (B(k + 19) And 8) <> 0
        f.Weight = MemInteger(p + 20)
        f.Size = MemLong(p + 22) / 10000
        Set TakeObject = f
    Else
        Take At, N, 8
        size = MemLong(p + 20)
        If MemLong(p + 16) <> &H746C Then Bad
        Take At, N, size
        If size = 0 Then Set TakeObject = NoPicture() Else Set TakeObject = PictureOf(p + 24, size, 0, 0, 0)
    End If
End Function
