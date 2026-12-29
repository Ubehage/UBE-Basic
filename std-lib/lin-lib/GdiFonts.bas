Attribute VB_Name = "GdiFonts"
' Fonts for forms on Linux: procedures with the names, parameters and meaning of Windows' own (compiler/DESIGN.md "Forms on Linux").
Option Explicit

Private Const LOOKS As Long = 64
Private mLooks(0 To LOOKS - 1) As FontLook    ' the ones used last, so that a font made again has its pictures at once
Private mNext As Long
Private mStock(0 To 1) As LongLong

Public Function CreateFontW(ByVal cHeight As Long, ByVal cWidth As Long, ByVal cEscapement As Long, ByVal cOrientation As Long, _
    ByVal cWeight As Long, ByVal bItalic As Long, ByVal bUnderline As Long, ByVal bStrikeOut As Long, ByVal iCharSet As Long, _
    ByVal iOutPrecision As Long, ByVal iClipPrecision As Long, ByVal iQuality As Long, ByVal iPitchAndFamily As Long, _
    ByVal pszFaceName As LongPtr) As LongPtr
    Dim name As String
    If pszFaceName <> 0 Then name = NameAt(pszFaceName)
    If name = "" Then name = "Arial"
    CreateFontW = NewFont(name, cHeight, cWidth, cWeight, bItalic <> 0, bUnderline <> 0, bStrikeOut <> 0, iCharSet)
End Function

Private Function NameAt(ByVal P As LongLong) As String
    Dim n As Long
    Do While n < 31
        If MemInteger(P + n * 2&) = 0 Then Exit Do
        n = n + 1
    Loop
    NameAt = Space$(n)
    If n > 0 Then MemCopy StrPtr(NameAt), P, n * 2&
End Function

' A new font's handle: its address, with a reference for the program.
Private Function NewFont(ByVal Name As String, ByVal Height As Long, ByVal Wide As Long, ByVal Weight As Long, ByVal Italic As Boolean, _
    ByVal Under As Boolean, ByVal Struck As Boolean, ByVal CharSet As Long) As LongLong
    Dim f As GdiFont
    Set f = New GdiFont
    f.Take Name, Height, Wide, Weight, Italic, Under, Struck, CharSet
    NewFont = GdiHandle(f)
End Function

' The look that has this key: one that was used lately, or a new one.
Public Function LookOf(ByVal Key As String) As FontLook
    Dim i As Long, old As FontLook, made As FontLook
    Set made = New FontLook
    made.Key = Key
    SysLockEnter FontLock
    For i = 0 To LOOKS - 1
        If mLooks(i) Is Nothing Then Exit For
        If mLooks(i).Key = Key Then Set LookOf = mLooks(i): Exit For
    Next
    If LookOf Is Nothing Then
        Set old = mLooks(mNext)                   ' (it goes away after the lock)
        Set mLooks(mNext) = made
        Set LookOf = made
        mNext = (mNext + 1) Mod LOOKS
    End If
    SysLockLeave FontLock
End Function

' How the font of a device context looks.
Public Function FontAt(ByVal Dc As LongLong) As FontLook
    Dim f As GdiFont
    Set f = DcFontThing(Dc)
    If f Is Nothing Then Set f = ThingAt(StockFont(13))       ' (none was selected yet)
    Set FontAt = f.Look()
End Function

' 13 SYSTEM_FONT, 17 DEFAULT_GUI_FONT and the other fonts of GetStockObject. They stay for the whole program: DeleteObject leaves them.
Public Function StockFont(ByVal Which As Long) As LongPtr
    Dim i As Long, h As LongLong
    i = IIf(Which = 17, 1, 0)
    If mStock(i) = 0 Then
        If i = 1 Then h = NewFont("MS Shell Dlg", -11, 0, 400, False, False, False, 0) Else h = NewFont("System", 16, 0, 700, False, False, False, 0)
        ThingAt(h).Lasting = True
        If AtomicCompareExchange(mStock(i), h, 0) <> 0 Then DropHandle h
    End If
    StockFont = mStock(i)
End Function

' lpName gets the font's name, up to c characters with the 0 at its end; how many it has.
Public Function GetTextFaceW(ByVal hDC As LongPtr, ByVal c As Long, ByVal lpName As LongPtr) As Long
    Dim s As String, n As Long
    s = FontAt(hDC).Shown
    n = Len(s)
    GetTextFaceW = n + 1
    If lpName = 0 Or c <= 0 Then Exit Function
    If n > c - 1 Then n = c - 1: GetTextFaceW = c
    If n > 0 Then MemCopy lpName, StrPtr(s), n * 2&
    MemInteger(lpName + n * 2&) = 0
End Function

Public Function GetCharWidth32W(ByVal hDC As LongPtr, ByVal iFirst As Long, ByVal iLast As Long, ByVal lpBuffer As LongPtr) As Long
    Dim f As FontLook, i As Long, c As Integer
    Set f = FontAt(hDC)
    For i = iFirst To iLast
        MemInteger(VarPtr(c)) = i
        MemLong(lpBuffer + (i - iFirst) * 4&) = f.Measure(VarPtr(c), 1, False, 0)
    Next
    GetCharWidth32W = 1
End Function

' lpInfo gets three Longs: the smallest distance before a character and after one (0 or less), and the smallest width.
Public Function GetCharWidthInfo(ByVal hDC As LongPtr, ByVal lpInfo As LongPtr) As Long
    FontAt(hDC).Bearings lpInfo
    GetCharWidthInfo = 1
End Function
