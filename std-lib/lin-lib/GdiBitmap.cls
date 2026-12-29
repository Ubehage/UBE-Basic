VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiBitmap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A bitmap: pixels of 1, 4, 8, 16, 24 or 32 bits in memory (CreateBitmap, CreateDIBSection). A pixel is moved about as a word, a Long: the pixel
' itself for 24 and 32 bits (blue lowest), its bits for the others, but -1 for a set pixel of 1 bit, so that all operations work on whole words.
Option Explicit
Inherits GdiThing

Private mMemory As LongLong
Private mTop As LongLong          ' the first pixel of the top row
Private mStride As LongLong       ' from a row to the one below (less than 0 when the lowest row comes first)
Private mWide As Long
Private mHigh As Long
Private mDepth As Long
Private mPlain As Boolean         ' two colors without a table of its own: 0 is the text color, 1 the background color
Private mSix As Boolean           ' 16 bits with 6 for green
Private mTable(0 To 255) As Long  ' the colors of 1, 4 and 8 bits
Private mColors As Long
Private mX1 As Long               ' what was drawn since the last GdiDirty
Private mY1 As Long
Private mX2 As Long
Private mY2 As Long
Private mSheet As Boolean         ' the picture of a window (GdiSetArea)

Friend Property Get Kind() As Long
    Kind = 7
End Property

Private Sub Class_Terminate()
    If mMemory <> 0 Then MemFree mMemory
End Sub

' Up: the lowest row comes first in memory. Align: rows start at multiples of so many bytes.
Friend Function Make(ByVal Wide As Long, ByVal High As Long, ByVal Depth As Long, ByVal Up As Boolean, ByVal Align As Long) As Boolean
    mWide = Wide: mHigh = High: mDepth = Depth
    mStride = ((Wide * CLngLng(Depth) + Align * 8 - 1) \ (Align * 8)) * Align
    If mStride * High > 2147483647 Then Exit Function
    mMemory = SysAlloc(mStride * High + 8)
    If mMemory = 0 Then Exit Function
    MemZero mMemory, mStride * High + 8
    mTop = mMemory
    If Up Then mTop = mMemory + mStride * (High - 1): mStride = -mStride
    mPlain = (Depth = 1)
    Make = True
End Function

' Its table of colors: Count of them at P (blue, green, red, nothing).
Friend Sub TakeColors(ByVal P As LongLong, ByVal Count As Long)
    Dim i As Long
    mPlain = False
    mColors = Count
    For i = 0 To Count - 1: mTable(i) = MemLong(P + i * 4) And &HFFFFFF: Next
End Sub

Friend Property Let SixGreen(ByVal Yes As Boolean)
    mSix = Yes
End Property

Friend Function Copy() As GdiBitmap
    Dim b As GdiBitmap
    Set b = New GdiBitmap
    If Not b.Make(mWide, mHigh, mDepth, False, 4) Then RaiseNumber 7
    b.CopyFrom Me
    Set Copy = b
End Function

Friend Sub CopyFrom(ByVal Other As GdiBitmap)
    Dim y As Long, i As Long
    For y = 0 To mHigh - 1: MemCopy mTop + y * mStride, Other.Row(y), mStride: Next
    mPlain = Other.Plain: mSix = Other.HasSix: mColors = Other.ColorCount
    For i = 0 To mColors - 1: mTable(i) = Other.TableColor(i): Next
End Sub

Friend Property Get Memory() As LongLong
    Memory = mMemory
End Property

' How many bytes the pixels take.
Friend Property Get Room() As LongLong
    Room = Abs(mStride) * mHigh
End Property

Friend Property Get Wide() As Long
    Wide = mWide
End Property

Friend Property Get High() As Long
    High = mHigh
End Property

Friend Property Get Depth() As Long
    Depth = mDepth
End Property

Friend Property Get Stride() As LongLong
    Stride = mStride
End Property

Friend Property Get Plain() As Boolean
    Plain = mPlain
End Property

Friend Property Get HasSix() As Boolean
    HasSix = mSix
End Property

Friend Property Get ColorCount() As Long
    ColorCount = mColors
End Property

Friend Property Get TableColor(ByVal I As Long) As Long
    TableColor = mTable(I)
End Property

Friend Property Get Row(ByVal Y As Long) As LongLong
    Row = mTop + Y * mStride
End Property

' ---------------------------------------------------------------- what was drawn

Friend Sub Touch(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    If mX2 = 0 Then
        mX1 = X1: mY1 = Y1: mX2 = X2: mY2 = Y2
    Else
        If X1 < mX1 Then mX1 = X1
        If Y1 < mY1 Then mY1 = Y1
        If X2 > mX2 Then mX2 = X2
        If Y2 > mY2 Then mY2 = Y2
    End If
    If mSheet Then SheetTouched
End Sub

Friend Property Let Sheet(ByVal Yes As Boolean)
    mSheet = Yes
End Property

Friend Function Dirty(R() As Long, ByVal Forget As Boolean) As Boolean
    If mX2 = 0 Then Exit Function
    R(0) = mX1: R(1) = mY1: R(2) = mX2: R(3) = mY2
    If Forget Then mX2 = 0
    Dirty = True
End Function

' ---------------------------------------------------------------- words

' N words from X, Y on go to P.
Friend Sub ReadWords(ByVal X As Long, ByVal Y As Long, ByVal N As Long, ByVal P As LongLong)
    Dim s As LongLong, i As Long
    s = mTop + Y * mStride
    Select Case mDepth
    Case 32
        MemCopy P, s + X * 4^, N * 4^
    Case 24
        For i = X To X + N - 1
            MemLong(P) = (MemInteger(s + i * 3^) And 65535) Or MemByte(s + i * 3^ + 2) * 65536
            P = P + 4
        Next
    Case 16
        For i = X To X + N - 1: MemLong(P) = MemInteger(s + i * 2^) And 65535: P = P + 4: Next
    Case 8
        For i = X To X + N - 1: MemLong(P) = MemByte(s + i): P = P + 4: Next
    Case 4
        For i = X To X + N - 1
            If (i And 1) = 0 Then MemLong(P) = MemByte(s + i \ 2) \ 16 Else MemLong(P) = MemByte(s + i \ 2) And 15
            P = P + 4
        Next
    Case 1
        For i = X To X + N - 1
            MemLong(P) = -((MemByte(s + i \ 8) \ BitOf(i)) And 1)
            P = P + 4
        Next
    End Select
End Sub

Friend Sub WriteWords(ByVal X As Long, ByVal Y As Long, ByVal N As Long, ByVal P As LongLong)
    Dim d As LongLong, i As Long, a As LongLong
    d = mTop + Y * mStride
    Select Case mDepth
    Case 32
        MemCopy d + X * 4^, P, N * 4^
    Case 24
        For i = X To X + N - 1
            a = d + i * 3^
            MemByte(a) = MemLong(P) And 255: MemByte(a + 1) = (MemLong(P) And 65280) \ 256: MemByte(a + 2) = (MemLong(P) And &HFF0000) \ 65536
            P = P + 4
        Next
    Case 16
        For i = X To X + N - 1: MemInteger(d + i * 2^) = Short(MemLong(P)): P = P + 4: Next
    Case 8
        For i = X To X + N - 1: MemByte(d + i) = MemLong(P) And 255: P = P + 4: Next
    Case 4
        For i = X To X + N - 1
            a = d + i \ 2
            If (i And 1) = 0 Then
                MemByte(a) = (MemByte(a) And 15) Or (MemLong(P) And 15) * 16
            Else
                MemByte(a) = (MemByte(a) And 240) Or (MemLong(P) And 15)
            End If
            P = P + 4
        Next
    Case 1
        For i = X To X + N - 1
            a = d + i \ 8
            If (MemLong(P) And 1) <> 0 Then MemByte(a) = MemByte(a) Or BitOf(i) Else MemByte(a) = MemByte(a) And (255 - BitOf(i))
            P = P + 4
        Next
    End Select
End Sub

Private Function BitOf(ByVal X As Long) As Long
    BitOf = ShiftLeft(1, 7 - (X And 7))
End Function

Private Function Short(ByVal V As Long) As Integer
    V = V And 65535
    If V > 32767 Then V = V - 65536
    Short = V
End Function

' The color (blue lowest) of a word; Fore and Back are those of the two values of a plain bitmap of 1 bit.
Friend Function ColorOf(ByVal V As Long, ByVal Fore As Long, ByVal Back As Long) As Long
    Dim r As Long, g As Long, b As Long
    Select Case mDepth
    Case 32, 24
        ColorOf = V And &HFFFFFF
    Case 16
        b = V And 31
        If mSix Then
            g = (V \ 32) And 63: r = V \ 2048
            g = g * 4 + g \ 16
        Else
            g = (V \ 32) And 31: r = (V \ 1024) And 31
            g = g * 8 + g \ 4
        End If
        ColorOf = (r * 8 + r \ 4) * 65536 + g * 256 + b * 8 + b \ 4
    Case 1
        If mPlain Then
            If V <> 0 Then ColorOf = Back Else ColorOf = Fore
        Else
            ColorOf = mTable(V And 1)
        End If
    Case Else
        ColorOf = mTable(V)
    End Select
End Function

' The word nearest to a color (blue lowest).
Friend Function WordOf(ByVal Color As Long) As Long
    Dim i As Long, far As Long, best As Long, d As Long
    Select Case mDepth
    Case 32, 24
        WordOf = Color
    Case 16
        If mSix Then
            WordOf = ((Color And &HF80000) \ 256) Or ((Color And &HFC00&) \ 32) Or ((Color And 255) \ 8)
        Else
            WordOf = ((Color And &HF80000) \ 512) Or ((Color And &HF800&) \ 64) Or ((Color And 255) \ 8)
        End If
    Case 1
        If mPlain Then
            WordOf = (Color = &HFFFFFF)
        Else
            WordOf = (Apart(Color, mTable(1)) < Apart(Color, mTable(0)))
        End If
    Case Else
        best = 2147483647
        For i = 0 To mColors - 1
            d = Apart(Color, mTable(i))
            If d < best Then best = d: far = i
            If d = 0 Then Exit For
        Next
        WordOf = far
    End Select
End Function

Private Function Apart(ByVal A As Long, ByVal B As Long) As Long
    Dim r As Long, g As Long, l As Long
    r = (A \ 65536 And 255) - (B \ 65536 And 255): g = (A \ 256 And 255) - (B \ 256 And 255): l = (A And 255) - (B And 255)
    Apart = r * r + g * g + l * l
End Function
