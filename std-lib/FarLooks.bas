Attribute VB_Name = "FarLooks"
' Fonts and pictures between an ActiveX control and its container (compiler/DESIGN.md "ActiveX controls"). A StdFont goes out as an object with
' OLE's IFontDisp and IFont, whose calls reach the StdFont itself (SysCom.FaceNew's layout, so that it comes back as the StdFont). A picture
' goes out as one of the system's own with the same image, and the container's fonts and pictures come in as copies.
Option Explicit

Private Const E_NOTIMPL As Long = &H80004001
Private Const LOOKS_TAIL As LongLong = &HAB0C3000AA00BA8B^        ' the second half of the GUIDs of IFont and IFontDisp
Private Const IID_FONT As LongLong = &H101AA874BEF6E002^
Private Const IID_FONTDISP As LongLong = &H101AA874BEF6E003^
Private Const TAIL As LongLong = &H46000000000000C0^

Private DispTable(0 To 6) As LongLong
Private FontTable(0 To 26) As LongLong

' From now on: SysCom asks LookOut and LookIn about objects that go and come.
Public Sub LooksReady()
    Dim k As Long, a As LongLong
    If LooksOut <> 0 Then Exit Sub
    For k = 0 To 1
        a = Choose(k + 1, VarPtr(DispTable(0)), VarPtr(FontTable(0)))
        MemLongLong(a) = AddressOf FontQuery: MemLongLong(a + 8) = AddressOf FaceAddRef: MemLongLong(a + 16) = AddressOf FaceRelease
    Next
    DispTable(3) = AddressOf ComInfoCount: DispTable(4) = AddressOf ComInfo: DispTable(5) = AddressOf FontIds: DispTable(6) = AddressOf FontInvoke
    FontTable(3) = AddressOf FoName: FontTable(4) = AddressOf FoSetName: FontTable(5) = AddressOf FoSize: FontTable(6) = AddressOf FoSetSize
    FontTable(7) = AddressOf FoBold: FontTable(8) = AddressOf FoSetBold: FontTable(9) = AddressOf FoItalic: FontTable(10) = AddressOf FoSetItalic
    FontTable(11) = AddressOf FoUnder: FontTable(12) = AddressOf FoSetUnder: FontTable(13) = AddressOf FoStrike: FontTable(14) = AddressOf FoSetStrike
    FontTable(15) = AddressOf FoWeight: FontTable(16) = AddressOf FoSetWeight: FontTable(17) = AddressOf FoCharset: FontTable(18) = AddressOf FoSetCharset
    FontTable(19) = AddressOf FoHandle: FontTable(20) = AddressOf FoClone: FontTable(21) = AddressOf FoEqual: FontTable(22) = AddressOf FoRatio
    FontTable(23) = AddressOf FoMetrics: FontTable(24) = AddressOf FoKeep: FontTable(25) = AddressOf FoKeep: FontTable(26) = AddressOf FoKeep
    LooksIn = AddressOf LookIn
    LooksOut = AddressOf LookOut
End Sub

Private Function ObjectAt(ByVal At As LongLong) As Object
    ObjAddRef At
    MemLongLong(VarPtr(ObjectAt)) = At
End Function

' The object of this component at At goes out: Out gets what others get for a font or a picture, 0 for all others.
Public Function LookOut(ByVal At As LongLong, ByVal Out As LongLong) As Long
    Dim o As Object, p As StdPicture, b() As Byte, k As LongLong
    MemLongLong(Out) = 0
    On Error GoTo Failed
    Set o = ObjectAt(At)
    If TypeOf o Is StdFont Then
        MemLongLong(Out) = FaceNew(At, 0, VarPtr(DispTable(0)))
    ElseIf TypeOf o Is StdPicture Then
        Set p = o
        If p.Type > 0 Then p.FileBytes b: k = UBound(b) + 1 Else ReDim b(0 To 0)
        MemLongLong(Out) = OlePictureOut(VarPtr(b(0)), k)
    End If
    Exit Function
Failed:
    ErrClear
End Function

' The object P of others comes in: Out gets the StdFont or StdPicture that is like it, 0: it is neither a font nor a picture.
Public Function LookIn(ByVal P As LongLong, ByVal Out As LongLong) As Long
    Dim g As Guid, q As LongLong, f As StdFont, t As LongLong, v As LongLong, k As Long, i As StdPicture, b() As Byte
    MemLongLong(Out) = 0
    On Error GoTo Failed
    g.Lo = IID_FONT: g.Hi = LOOKS_TAIL
    If ComCall(P, 0, VarPtr(g), VarPtr(q)) >= 0 And q <> 0 Then
        Set f = New StdFont
        If ComCall(q, 3, VarPtr(t)) >= 0 Then f.Name = TextOf(t): SysFreeString t
        If ComCall(q, 5, VarPtr(v)) >= 0 Then If v > 0 Then f.Size = CCur(v / 10000)
        v = 0: k = ComCall(q, 15, VarPtr(v)): f.Weight = v And &H7FFF
        v = 0: k = ComCall(q, 9, VarPtr(v)): f.Italic = (v And &HFFFFFFFF^) <> 0
        v = 0: k = ComCall(q, 11, VarPtr(v)): f.Underline = (v And &HFFFFFFFF^) <> 0
        v = 0: k = ComCall(q, 13, VarPtr(v)): f.Strikethrough = (v And &HFFFFFFFF^) <> 0
        v = 0: k = ComCall(q, 17, VarPtr(v)): f.Charset = v And &H7FFF
        ObjRelease q
        q = MemLongLong(VarPtr(f))
        ObjAddRef q
        MemLongLong(Out) = q
    ElseIf OlePictureIn(P, b) Then
        Set i = New StdPicture
        If UBound(b) < 1 Then
            i.TakeNone
        ElseIf Not i.Take(VarPtr(b(0)), UBound(b) + 1, 0, 0, 0) Then
            Exit Function
        End If
        q = MemLongLong(VarPtr(i))
        ObjAddRef q
        MemLongLong(Out) = q
    End If
    Exit Function
Failed:
    ErrClear
End Function

Private Function TextOf(ByVal B As LongLong) As String
    TextOf = StrTake(OwnText(B))
End Function

Private Function FontAt(ByVal This As LongLong) As StdFont
    Set FontAt = ObjectAt(MemLongLong(This + 16))
End Function

' ---------------------------------------------------------------- IFontDisp

Public Function FontQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, hi As LongLong, at As LongLong
    lo = MemLongLong(Iid): hi = MemLongLong(Iid + 8): at = MemLongLong(This + 16)
    If (hi = TAIL And (lo = 0 Or lo = &H20400^)) Or (hi = LOOKS_TAIL And lo = IID_FONTDISP) Then
        MemLongLong(Out) = FaceNew(at, 0, VarPtr(DispTable(0)))
    ElseIf hi = LOOKS_TAIL And lo = IID_FONT Then
        MemLongLong(Out) = FaceNew(at, 0, VarPtr(FontTable(0)))
    Else
        FontQuery = ComQuery(at, Iid, Out)
    End If
End Function

Public Function FontIds(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Names As LongLong, ByVal Count As Long, ByVal Lcid As Long, _
    ByVal Ids As LongLong) As Long
    Dim k As Long, id As Long
    For k = 1 To Count - 1: MemLong(Ids + 4 * k) = -1: Next
    id = -1
    Select Case LCase$(ComWide(MemLongLong(Names)))
    Case "name": id = 0
    Case "size": id = 2
    Case "bold": id = 3
    Case "italic": id = 4
    Case "underline": id = 5
    Case "strikethrough": id = 6
    Case "weight": id = 7
    Case "charset": id = 8
    End Select
    MemLong(Ids) = id
    If id = -1 Or Count > 1 Then FontIds = &H80020006
End Function

Public Function FontInvoke(ByVal This As LongLong, ByVal Id As Long, ByVal Iid As LongLong, ByVal Lcid As Long, ByVal Flags As Long, _
    ByVal Params As LongLong, ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    Dim f As StdFont, v As Variant
    If Id < 0 Or Id = 1 Or Id > 8 Then FontInvoke = &H80020003: Exit Function
    Set f = FontAt(This)
    On Error GoTo Failed
    If (Flags And 12) = 0 Then
        If MemLong(Params + 16) <> 0 Then FontInvoke = &H8002000E: Exit Function
        If Result = 0 Then Exit Function
        Select Case Id
        Case 0: v = f.Name
        Case 2: v = f.Size
        Case 3: v = f.Bold
        Case 4: v = f.Italic
        Case 5: v = f.Underline
        Case 6: v = f.Strikethrough
        Case 7: v = f.Weight
        Case 8: v = f.Charset
        End Select
        MemZero Result, 24
        ValueOut Result, VarPtr(v)
        Exit Function
    End If
    If MemLong(Params + 16) <> 1 Then FontInvoke = &H8002000E: Exit Function
    ValueIn VarPtr(v), MemLongLong(Params)
    Select Case Id
    Case 0: f.Name = v
    Case 2: f.Size = v
    Case 3: f.Bold = v
    Case 4: f.Italic = v
    Case 5: f.Underline = v
    Case 6: f.Strikethrough = v
    Case 7: f.Weight = v
    Case 8: f.Charset = v
    End Select
    Exit Function
Failed:
    FontInvoke = Wrongly()
End Function

' The error that has just happened, as COM's number for it.
Private Function Wrongly() As Long
    Wrongly = &H800A0000 Or (Err.Number And 65535)
    If Err.Number = 13 Then Wrongly = &H80020005
    ErrClear
End Function

' ---------------------------------------------------------------- IFont

Public Function FoName(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim s As String
    s = FontAt(This).Name
    MemLongLong(Out) = NewText(StrPtr(s))
End Function

Public Function FoSetName(ByVal This As LongLong, ByVal Text As LongLong) As Long
    On Error GoTo Failed
    FontAt(This).Name = TextOf(Text)
    Exit Function
Failed:
    FoSetName = Wrongly()
End Function

' (a Currency has the bits of a whole number of ten thousandths)
Public Function FoSize(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = CLngLng(FontAt(This).Size * 10000)
End Function

Public Function FoSetSize(ByVal This As LongLong, ByVal Size As LongLong) As Long
    On Error GoTo Failed
    FontAt(This).Size = CCur(Size / 10000)
    Exit Function
Failed:
    FoSetSize = Wrongly()
End Function

Public Function FoBold(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLong(Out) = -CLng(FontAt(This).Bold)
End Function

Public Function FoSetBold(ByVal This As LongLong, ByVal Wanted As Long) As Long
    FontAt(This).Bold = (Wanted <> 0)
End Function

Public Function FoItalic(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLong(Out) = -CLng(FontAt(This).Italic)
End Function

Public Function FoSetItalic(ByVal This As LongLong, ByVal Wanted As Long) As Long
    FontAt(This).Italic = (Wanted <> 0)
End Function

Public Function FoUnder(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLong(Out) = -CLng(FontAt(This).Underline)
End Function

Public Function FoSetUnder(ByVal This As LongLong, ByVal Wanted As Long) As Long
    FontAt(This).Underline = (Wanted <> 0)
End Function

Public Function FoStrike(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLong(Out) = -CLng(FontAt(This).Strikethrough)
End Function

Public Function FoSetStrike(ByVal This As LongLong, ByVal Wanted As Long) As Long
    FontAt(This).Strikethrough = (Wanted <> 0)
End Function

Public Function FoWeight(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemInteger(Out) = FontAt(This).Weight
End Function

Public Function FoSetWeight(ByVal This As LongLong, ByVal Weight As Integer) As Long
    FontAt(This).Weight = Weight
End Function

Public Function FoCharset(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemInteger(Out) = FontAt(This).Charset
End Function

Public Function FoSetCharset(ByVal This As LongLong, ByVal Charset As Integer) As Long
    FontAt(This).Charset = Charset
End Function

Public Function FoHandle(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = FontAt(This).Handle()
End Function

Public Function FoClone(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim f As StdFont
    Set f = New StdFont
    f.Take FontAt(This)
    MemLongLong(Out) = FaceNew(MemLongLong(VarPtr(f)), 0, VarPtr(FontTable(0)))
End Function

Public Function FoEqual(ByVal This As LongLong, ByVal Other As LongLong) As Long
    Dim q As LongLong, a As StdFont, b As StdFont
    If Other = 0 Then FoEqual = &H80004003: Exit Function
    Set a = FontAt(This)
    q = SysComInner(Other)
    If q <> 0 Then ObjAddRef q Else LookIn Other, VarPtr(q)
    If q = 0 Then FoEqual = 1: Exit Function
    Set b = ObjectAt(q)
    ObjRelease q
    FoEqual = 1
    If a.Name = b.Name And a.Size = b.Size And a.Weight = b.Weight And a.Italic = b.Italic And a.Underline = b.Underline Then
        If a.Strikethrough = b.Strikethrough And a.Charset = b.Charset Then FoEqual = 0
    End If
End Function

Public Function FoRatio(ByVal This As LongLong, ByVal Logical As Long, ByVal Himetric As Long) As Long
End Function

Public Function FoMetrics(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim dc As LongLong, old As LongLong
    dc = Win32.GetDC(0)
    old = Win32.SelectObject(dc, FontAt(This).Handle())
    Win32.GetTextMetricsW dc, Out
    old = Win32.SelectObject(dc, old)
    Win32.ReleaseDC 0, dc
End Function

' AddRefHfont, ReleaseHfont, SetHdc: Windows' font lives as long as the StdFont has it.
Public Function FoKeep(ByVal This As LongLong, ByVal Handle As LongLong) As Long
End Function
