VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PdfDc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A device context for paper: what is drawn becomes a PDF file with lines, shapes, pictures and text as they are, not pixels. The unit is a dot of the
' printer. All that is drawn on a page is remembered until the page is finished: what PDF cannot do (drawing modes that look at what is there, brushes that
' are pictures, copying from the page) is worked out on a picture of that part of the page, made by drawing it once more on a bitmap (Replay).
Option Explicit
Inherits GdiDc

Private Enum OpKind
    OpLine
    OpBox
    OpRound
    OpOval
    OpArc
    OpPath
    OpBrush
    OpColor
    OpFocus
    OpCopy
    OpBlend
    OpText
End Enum

Private Type PdfLook              ' what is selected, as something is drawn
    Pen As GdiPen                 ' its width in dots
    Brush As GdiBrush
    Clip As GdiRegion
    Fore As Long
    Back As Long
    Mode As Long
    Rop As Long
    FillMode As Long
    Stretch As Long
    BrushX As Long
    BrushY As Long
End Type

Private Type PdfOp                ' something that was drawn, all in the device's coordinates
    Kind As Long
    Look As Long
    A(0 To 9) As Long             ' corners, sizes ...
    Rop As Long
    Box(0 To 3) As Long           ' the dots it may touch
    Thing As GdiThing             ' a brush or a picture
    Path As GdiPath
    First As Long                 ' of the letters of a text
    Count As Long
End Type

Private Type PdfPicture
    Key As String                 ' what is on it
    Id As Long
End Type

Private Type Letter
    From As GlyphSource
    X As Long                     ' where it stands
    Y As Long
End Type

Private Const BOW As Double = 0.5522847498
Private Const THIN As Double = 0.96       ' a line of one dot: a little less, or it would touch the next dots too

Private mQueue As PrintQueue
Private mSet() As Byte            ' the settings of now, and those that the job began with
Private mJob() As Byte
Private mSize(0 To 7) As Long     ' PrintQueue.PageOf
Private mWide As Long             ' the paper, hundredths of a millimeter
Private mTall As Long
Private mDots As Long             ' how many dots a pixel of a hatch or dash is

Private mTitle As String
Private mFile As PdfFile          ' Nothing: no document
Private mFonts As PdfFonts
Private mPages As String          ' the numbers of their objects
Private mPageCount As Long
Private mTree As Long             ' the objects for the list of pages and for what they use
Private mUsed As Long
Private mPictures() As PdfPicture ' those that are in the file
Private mPictureCount As Long
Private mNames As String

Private mOnPage As Boolean
Private mLooks() As PdfLook
Private mLookCount As Long
Private mOps() As PdfOp
Private mOpCount As Long
Private mDone As Long             ' so many of them are on the page
Private mLetters As ByteList      ' of type Letter
Private mWait As Boolean          ' a part of the page is to become a picture
Private mPart(0 To 3) As Long

Private mOut As ByteList          ' the page's content
Private mClipped As Long          ' the look whose clipping is on now, -1: none is
Private mFill As Long             ' the colors and the width of lines that are on now, -1: not known
Private mLine As Long
Private mPenWide As Double
Private mNarrow As Double         ' how wide the letters are, against their height

Private Sub Class_Terminate()
    Forget
    BytesFree mLetters
    BytesFree mOut
End Sub

' ---------------------------------------------------------------- the paper

Friend Sub Setup(ByVal Queue As PrintQueue, Settings() As Byte)
    Set mQueue = Queue
    mSet = Settings
    mQueue.PageOf mSet, mSize, mWide, mTall
    mDots = Int(mSize(1) / 96 + 0.5)
    If mDots < 1 Then mDots = 1
End Sub

Friend Property Get Queue() As PrintQueue
    Set Queue = mQueue
End Property

Friend Function Cap(ByVal Index As Long, ByRef Value As Long) As Boolean
    Cap = True
    Select Case Index
    Case 2: Value = 2                                      ' TECHNOLOGY: DT_RASPRINTER
    Case 4: Value = Int(mSize(2) * 25.4 / mSize(0) + 0.5)
    Case 6: Value = Int(mSize(3) * 25.4 / mSize(1) + 0.5)
    Case 8, 118: Value = mSize(2)
    Case 10, 117: Value = mSize(3)
    Case 88, 90: Value = mSize((Index - 88) \ 2)
    Case 110 To 113: Value = mSize(Index - 106)            ' PHYSICALWIDTH, PHYSICALHEIGHT, PHYSICALOFFSETX, PHYSICALOFFSETY
    Case Else: Cap = False
    End Select
End Function

' ---------------------------------------------------------------- the document

Friend Property Get File() As PdfFile
    Set File = mFile
End Property

Friend Property Get Title() As String
    Title = mTitle
End Property

' What the server is told of a document: as the settings were when it began.
Friend Sub DescribeJob(B As ByteList)
    If mFile Is Nothing Then mQueue.Describe B, mSet Else mQueue.Describe B, mJob
End Sub

Friend Function StartDoc(ByVal Title As String) As Boolean
    If Not mFile Is Nothing Then Exit Function
    Set mFile = New PdfFile
    If Not mFile.Start() Then Set mFile = Nothing: Exit Function
    Set mFonts = New PdfFonts
    ReDim mPictures(0 To 15)
    mPictureCount = 0
    mTitle = Title
    mPages = "": mPageCount = 0: mNames = ""
    mTree = mFile.NewId(): mUsed = mFile.NewId()
    mJob = mSet
    StartDoc = True
End Function

Friend Function StartPage() As Boolean
    Dim x As Double, y As Double
    If mFile Is Nothing Or mOnPage Then Exit Function
    Forget
    mOnPage = True
    ' a dot is the unit, 0, 0 the first one that can be printed, down is more; nothing goes beyond what can be printed
    x = Across(): y = Down()
    BytesText mOut, "q 1 J 1 j "
    BytesReal mOut, x
    BytesText mOut, "0 0 "
    BytesReal mOut, -y
    BytesReal mOut, mSize(6) * x
    BytesReal mOut, Points(mTall) - mSize(7) * y
    BytesText mOut, "cm "
    Rect 0, 0, mSize(2), mSize(3)
    BytesText mOut, "W n q" & vbLf
    FreshState
    StartPage = True
End Function

' The points (1/72 inch) that a dot is wide and high.
Private Function Across() As Double
    Across = Points(mWide) / mSize(4)
End Function

Private Function Down() As Double
    Down = Points(mTall) / mSize(5)
End Function

Private Function Points(ByVal Hundredths As Long) As Double
    Points = Hundredths * 72# / 2540
End Function

Private Sub BytesReal(B As ByteList, ByVal V As Double)
    BytesText B, Replace(Format$(V, "0.#########"), ",", ".") & " "
End Sub

Friend Function EndPage() As Boolean
    Dim id As Long, body As Long, n As LongLong
    If Not mOnPage Then Exit Function
    CatchUp
    If mWait Then PutPicture mOpCount
    BytesText mOut, "Q Q" & vbLf
    body = mFile.NewId(): id = mFile.NewId()
    mFile.StreamBegin body, ""
    mFile.StreamBytes mOut.At, mOut.Count
    mFile.StreamEnd n
    mFile.Begin id
    mFile.Text "<</Type/Page/Parent " & mTree & " 0 R/Resources " & mUsed & " 0 R/MediaBox[0 0 "
    Dim b As ByteList
    BytesNumber b, Points(mWide)
    BytesNumber b, Points(mTall)
    mFile.Bytes b
    BytesFree b
    mFile.Text "]/Contents " & body & " 0 R>>"
    mFile.Finish
    mPages = mPages & id & " 0 R "
    mPageCount = mPageCount + 1
    Forget
    EndPage = Not mFile.Bad
End Function

' The page's memory is given back.
Private Sub Forget()
    Dim i As Long
    For i = 0 To mOpCount - 1: PathFree mOps(i).Path: Next
    mOpCount = 0: mDone = 0: mLookCount = 0
    Erase mOps
    Erase mLooks
    mLetters.Count = 0: mOut.Count = 0
    mWait = False: mOnPage = False
End Sub

Friend Function EndDoc() As Boolean
    Dim root As Long, info As Long, i As Long, s As String
    If mFile Is Nothing Then Exit Function
    If mOnPage Then EndPage
    mFonts.WriteAll mFile
    mFile.Whole mUsed, "<</Font<<" & mFonts.Names() & ">>/XObject<<" & mNames & ">>>>"
    mFile.Whole mTree, "<</Type/Pages/Count " & mPageCount & "/Kids[" & mPages & "]>>"
    root = mFile.NewId(): info = mFile.NewId()
    mFile.Whole root, "<</Type/Catalog/Pages " & mTree & " 0 R/ViewerPreferences<</PrintScaling/None>>>>"
    For i = 1 To Len(mTitle): s = s & Right$("000" & Hex$(AscW(Mid$(mTitle, i, 1))), 4): Next
    mFile.Whole info, "<</Title<FEFF" & s & ">/Producer(UBE)>>"
    EndDoc = mFile.Complete(root, info)
End Function

Friend Sub DropDoc()
    Forget
    Set mFile = Nothing
    Set mFonts = Nothing
    Erase mPictures
End Sub

' ---------------------------------------------------------------- what is drawn, remembered

Private Function LookNow() As Long
    Dim n As PdfLook, x As Long, y As Long, w As Long, p As GdiPen
    Position x, y, n.BrushX, n.BrushY
    Set n.Pen = Pen: Set n.Brush = Brush: Set n.Clip = Clip
    n.Fore = Fore: n.Back = Back: n.Mode = Mode: n.Rop = Rop: n.FillMode = FillMode: n.Stretch = Stretch
    LookNow = mLookCount - 1
    If mLookCount > 0 Then
        w = mLooks(LookNow).Pen.Wide
        If SameLook(n, mLooks(LookNow)) Then If w = PenDots(n.Pen) Then Exit Function
        If mLookCount > UBound(mLooks) Then ReDim Preserve mLooks(0 To mLookCount * 2)
    Else
        ReDim mLooks(0 To 15)
    End If
    w = PenDots(n.Pen)
    If w <> n.Pen.Wide Then Set p = New GdiPen: p.Take n.Pen.Style, w, n.Pen.Color: Set n.Pen = p
    mLooks(mLookCount) = n
    LookNow = mLookCount
    mLookCount = mLookCount + 1
End Function

Private Function PenDots(ByVal P As GdiPen) As Long
    PenDots = P.Wide
    If MapMode <> 1 Then PenDots = Abs(ToX(P.Wide) - ToX(0))
End Function

Private Function SameLook(A As PdfLook, B As PdfLook) As Boolean
    If A.Fore <> B.Fore Or A.Back <> B.Back Or A.Mode <> B.Mode Or A.Rop <> B.Rop Then Exit Function
    If A.FillMode <> B.FillMode Or A.Stretch <> B.Stretch Or A.BrushX <> B.BrushX Or A.BrushY <> B.BrushY Then Exit Function
    If A.Pen.Style <> B.Pen.Style Or A.Pen.Color <> B.Pen.Color Then Exit Function
    If Not A.Brush Is B.Brush Then
        If A.Brush.Style <> 0 Or B.Brush.Style <> 0 Or A.Brush.Color <> B.Brush.Color Then Exit Function
    End If
    SameLook = SameClip(A.Clip, B.Clip)
End Function

Private Function SameClip(ByVal A As GdiRegion, ByVal B As GdiRegion) As Boolean
    Dim r As GdiRects, s As GdiRects, i As LongLong
    If A Is B Then SameClip = True: Exit Function
    If A Is Nothing Or B Is Nothing Then Exit Function
    A.Give r
    B.Give s
    If r.Count <> s.Count Then Exit Function
    For i = 0 To r.Count * 16^ - 4 Step 4
        If MemLong(r.At + i) <> MemLong(s.At + i) Then Exit Function
    Next
    SameClip = True
End Function

' Remembers what was drawn. X1 ... Y2: the dots that it touches, Far of them more to all sides.
Private Sub Remember(O As PdfOp, ByVal Look As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Far As Long)
    Dim r As GdiRects, i As Long, b(0 To 3) As Long
    O.Look = Look
    O.Box(0) = IIf(X1 < X2, X1, X2) - Far: O.Box(1) = IIf(Y1 < Y2, Y1, Y2) - Far
    O.Box(2) = IIf(X1 < X2, X2, X1) + Far: O.Box(3) = IIf(Y1 < Y2, Y2, Y1) + Far
    b(2) = mSize(2): b(3) = mSize(3)
    Cut O.Box, b
    If Not mLooks(Look).Clip Is Nothing Then
        mLooks(Look).Clip.Give r
        If r.Count = 0 Then PathFree O.Path: Exit Sub
        b(0) = 2147483647: b(1) = b(0): b(2) = -b(0): b(3) = b(2)
        For i = 0 To r.Count * 4 - 1
            If (i And 2) = 0 Then
                If MemLong(r.At + i * 4^) < b(i And 3) Then b(i And 3) = MemLong(r.At + i * 4^)
            ElseIf MemLong(r.At + i * 4^) > b(i And 3) Then
                b(i And 3) = MemLong(r.At + i * 4^)
            End If
        Next
        Cut O.Box, b
    End If
    If O.Box(0) >= O.Box(2) Or O.Box(1) >= O.Box(3) Then PathFree O.Path: Exit Sub
    If mOpCount = 0 Then
        ReDim mOps(0 To 63)
    ElseIf mOpCount > UBound(mOps) Then
        ReDim Preserve mOps(0 To mOpCount * 2)
    End If
    mOps(mOpCount) = O
    mOpCount = mOpCount + 1
End Sub

' Box A becomes what is in B too.
Private Sub Cut(A() As Long, B() As Long)
    Dim i As Long
    For i = 0 To 1
        If B(i) > A(i) Then A(i) = B(i)
        If B(i + 2) < A(i + 2) Then A(i + 2) = B(i + 2)
    Next
End Sub

Private Function Meet(A() As Long, B() As Long) As Boolean
    Meet = A(0) < B(2) And B(0) < A(2) And A(1) < B(3) And B(1) < A(3)
End Function

Private Sub Swap(ByRef A As Long, ByRef B As Long)
    Dim t As Long
    If A > B Then t = A: A = B: B = t
End Sub

' ---------------------------------------------------------------- the drawing calls

Friend Sub LineTo(ByVal X As Long, ByVal Y As Long)
    Dim o As PdfOp, a As Long, b As Long, c As Long, d As Long, l As Long
    Position a, b, c, d
    c = X: d = Y
    MoveTo c, d
    If Not mOnPage Then Exit Sub
    o.A(0) = ToX(a): o.A(1) = ToY(b): o.A(2) = ToX(X): o.A(3) = ToY(Y)
    l = LookNow()
    ' (the dashes of a line go on where those of the last one ended)
    If mOpCount > 0 Then
        With mOps(mOpCount - 1)
            If .Kind = OpLine And .Look = l And .A(2) = o.A(0) And .A(3) = o.A(1) Then o.A(4) = .A(4) + Most(.A(2) - .A(0), .A(3) - .A(1))
        End With
    End If
    Remember o, l, o.A(0), o.A(1), o.A(2), o.A(3), mLooks(l).Pen.Wide + 1
    CatchUp
End Sub

Private Function Most(ByVal A As Long, ByVal B As Long) As Long
    A = Abs(A): B = Abs(B)
    If A > B Then Most = A Else Most = B
End Function

' A shape in a box, from its corners in the program's coordinates. False: there is none.
Private Function Boxed(O As PdfOp, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Boolean
    O.A(0) = ToX(X1): O.A(1) = ToY(Y1): O.A(2) = ToX(X2): O.A(3) = ToY(Y2)
    Swap O.A(0), O.A(2)
    Swap O.A(1), O.A(3)
    Boxed = mOnPage And O.A(0) < O.A(2) And O.A(1) < O.A(3)
End Function

Private Sub KeepShape(O As PdfOp, ByVal Kind As Long)
    Dim l As Long
    O.Kind = Kind
    l = LookNow()
    Remember O, l, O.A(0), O.A(1), O.A(2), O.A(3), mLooks(l).Pen.Wide + 1
    CatchUp
End Sub

Friend Sub Rectangle(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim o As PdfOp
    If Boxed(o, X1, Y1, X2, Y2) Then KeepShape o, OpBox
End Sub

Friend Sub RoundRect(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal W As Long, ByVal H As Long)
    Dim o As PdfOp
    If Not Boxed(o, X1, Y1, X2, Y2) Then Exit Sub
    o.A(4) = Abs(ToX(W) - ToX(0)): o.A(5) = Abs(ToY(H) - ToY(0))
    KeepShape o, IIf(o.A(4) = 0 Or o.A(5) = 0, OpBox, OpRound)
End Sub

Friend Sub Ellipse(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim o As PdfOp
    If Boxed(o, X1, Y1, X2, Y2) Then KeepShape o, OpOval
End Sub

Friend Sub Arc(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal X3 As Long, ByVal Y3 As Long, _
    ByVal X4 As Long, ByVal Y4 As Long, ByVal How As Long)
    Dim o As PdfOp
    If Not Boxed(o, X1, Y1, X2, Y2) Then Exit Sub
    o.A(4) = ToX(X3): o.A(5) = ToY(Y3): o.A(6) = ToX(X4): o.A(7) = ToY(Y4): o.A(8) = How
    KeepShape o, OpArc
End Sub

Friend Sub DrawPath(P As GdiPath, ByVal Filled As Boolean)
    Dim o As PdfOp, b(0 To 3) As Long, i As Long
    If Not mOnPage Or P.Count = 0 Then Exit Sub
    o.Path.At = MemAlloc(P.Count * P_SIZE): o.Path.Count = P.Count: o.Path.Room = P.Count
    MemCopy o.Path.At, P.At, P.Count * P_SIZE
    PathBox P, b
    For i = 0 To 3: o.A(i) = b(i): Next
    o.A(8) = -Filled
    KeepShape o, OpPath
End Sub

Friend Sub BrushBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal B As GdiBrush, ByVal Rop As Long)
    Dim o As PdfOp
    If Not mOnPage Or X1 >= X2 Or Y1 >= Y2 Then Exit Sub
    o.Kind = OpBrush: o.Rop = Rop
    o.A(0) = X1: o.A(1) = Y1: o.A(2) = X2: o.A(3) = Y2
    Set o.Thing = B
    Remember o, LookNow(), X1, Y1, X2, Y2, 0
    CatchUp
End Sub

Friend Sub FillColor(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    Dim o As PdfOp
    If Not Boxed(o, X1, Y1, X2, Y2) Then Exit Sub
    o.Kind = OpColor: o.Rop = Color And &HFFFFFF
    Remember o, LookNow(), o.A(0), o.A(1), o.A(2), o.A(3), 0
    CatchUp
End Sub

Friend Sub SetPixel(ByVal X As Long, ByVal Y As Long, ByVal Color As Long)
    Dim b As GdiBrush
    Set b = New GdiBrush
    b.Take 0, Color, 0
    X = ToX(X): Y = ToY(Y)
    BrushBox X, Y, X + 1, Y + 1, b, Rop
End Sub

Friend Function PixelAt(ByVal X As Long, ByVal Y As Long) As Long
    X = ToX(X): Y = ToY(Y)
    PixelAt = -1
    If mOnPage And X >= 0 And Y >= 0 And X < mSize(2) And Y < mSize(3) Then PixelAt = Swapped(MemLong(Replay(X, Y, 1, 1, mOpCount).Map.Memory) And &HFFFFFF)
End Function

Friend Sub FocusFrame(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim o As PdfOp
    If Boxed(o, X1, Y1, X2, Y2) Then KeepShape o, OpFocus
End Sub

Friend Sub Blit(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Src As GdiDc, ByVal SX As Long, ByVal SY As Long, _
    ByVal SW As Long, ByVal SH As Long, ByVal Rop As Long, Optional ByVal Dib As Boolean)
    KeepCopy X, Y, W, H, Src, SX, SY, SW, SH, Rop, OpCopy, Dib
End Sub

Friend Function Blend(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Src As GdiDc, ByVal SX As Long, ByVal SY As Long, _
    ByVal SW As Long, ByVal SH As Long, ByVal Alpha As Long, ByVal Own As Boolean) As Boolean
    If W < 0 Or H < 0 Or SW < 0 Or SH < 0 Then Exit Function
    Blend = KeepCopy(X, Y, W, H, Src, SX, SY, SW, SH, Alpha, OpBlend, Own)
End Function

' A picture is copied: its pixels are kept, as the program may change them. Own: as Blend has it, or Dib of Blit.
Private Function KeepCopy(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Src As GdiDc, ByVal SX As Long, ByVal SY As Long, _
    ByVal SW As Long, ByVal SH As Long, ByVal Rop As Long, ByVal Kind As Long, ByVal Own As Boolean) As Boolean
    Dim o As PdfOp, l As Long, t As Long, r As Long, b As Long, m As GdiBitmap, d As GdiDc
    If Not mOnPage Then KeepCopy = True: Exit Function
    If W = 0 Or H = 0 Or SW = 0 Or SH = 0 Then Exit Function
    l = IIf(SW < 0, SX + SW + 1, SX): t = IIf(SH < 0, SY + SH + 1, SY)
    Set Src = Src.Shown(l, t, Abs(SW), Abs(SH))
    If Src.Map Is Nothing Then Exit Function
    r = l + Abs(SW): b = t + Abs(SH)
    If l < -Src.OrgX Then l = -Src.OrgX
    If t < -Src.OrgY Then t = -Src.OrgY
    If r > Src.Map.Wide - Src.OrgX Then r = Src.Map.Wide - Src.OrgX
    If b > Src.Map.High - Src.OrgY Then b = Src.Map.High - Src.OrgY
    If l >= r Or t >= b Then Exit Function
    Set m = New GdiBitmap
    If Not m.Make(r - l, b - t, 32, False, 4) Then Exit Function
    Set d = New GdiDc
    d.UseBitmap m
    d.Fore = Fore: d.Back = Back
    d.Blit 0, 0, r - l, b - t, Src, l, t, r - l, b - t, 204
    o.Kind = Kind: o.Rop = Rop: o.Count = -Own
    o.A(0) = X: o.A(1) = Y: o.A(2) = W: o.A(3) = H: o.A(4) = SX: o.A(5) = SY: o.A(6) = SW: o.A(7) = SH: o.A(8) = l: o.A(9) = t
    Set o.Thing = m
    Remember o, LookNow(), X, Y, X + W, Y + H, 1
    CatchUp
    KeepCopy = True
End Function

' A character. The text part has written how it was drawn just before its pixels (GlyphSource). The letters of a text go
' onto the page together, later (CatchUp).
Friend Sub Glyph(ByVal X As Long, ByVal Y As Long, ByVal Bits As LongLong, ByVal Stride As LongLong, ByVal Wide As Long, ByVal High As Long)
    Dim n As Letter, look As Long, o As PdfOp, i As Long, m As GdiBitmap, c As Long, a As Long, b(0 To 3) As Long
    If Not mOnPage Then Exit Sub
    X = ToX(X): Y = ToY(Y)
    look = LookNow()
    MemCopy VarPtr(n), Bits - LenB(n.From), LenB(n.From)
    If n.From.Face = 0 Then
        ' only a picture: as one whose pixels cover more or less
        If Wide <= 0 Or High <= 0 Then Exit Sub
        Set m = New GdiBitmap
        If Not m.Make(Wide, High, 32, False, 4) Then Exit Sub
        c = Swapped(Fore)
        For i = 0 To Wide * High - 1
            a = MemByte(Bits + (i \ Wide) * Stride + i Mod Wide)
            MemByte(m.Memory + i * 4^) = (c And 255) * a \ 255
            MemByte(m.Memory + i * 4^ + 1) = (c \ 256 And 255) * a \ 255
            MemByte(m.Memory + i * 4^ + 2) = (c \ 65536) * a \ 255
            MemByte(m.Memory + i * 4^ + 3) = a
        Next
        o.Kind = OpBlend: o.Rop = 255: o.Count = 1
        o.A(0) = X: o.A(1) = Y: o.A(2) = Wide: o.A(3) = High: o.A(6) = Wide: o.A(7) = High
        Set o.Thing = m
        Remember o, look, X, Y, X + Wide, Y + High, 0
        Exit Sub
    End If
    n.X = X - n.From.Left: n.Y = Y + n.From.Top
    b(0) = X - 2: b(1) = Y - 2: b(2) = X + Wide + 2: b(3) = Y + High + 2
    i = 1
    If mOpCount > mDone Then
        If mOps(mOpCount - 1).Kind = OpText And mOps(mOpCount - 1).Look = look Then
            i = 0
            With mOps(mOpCount - 1)
                .Count = .Count + 1
                If b(0) < .Box(0) Then .Box(0) = b(0)
                If b(1) < .Box(1) Then .Box(1) = b(1)
                If b(2) > .Box(2) Then .Box(2) = b(2)
                If b(3) > .Box(3) Then .Box(3) = b(3)
            End With
        End If
    End If
    If i = 1 Then
        o.Kind = OpText: o.First = mLetters.Count \ LenB(n): o.Count = 1
        i = mOpCount
        Remember o, look, b(0), b(1), b(2), b(3), 0
        If mOpCount = i Then Exit Sub
    End If
    BytesCopy mLetters, VarPtr(n), LenB(n)
End Sub

' ---------------------------------------------------------------- a part of the page as a picture

' The page's part from X, Y on, as the first Count things on it make it, as a context to copy from.
Private Function Replay(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Count As Long) As GdiDc
    Dim d As GdiDc, m As GdiBitmap, r(0 To 3) As Long, i As Long, look As Long, b(0 To 3) As Long
    Set m = New GdiBitmap
    Set d = New GdiDc
    If Not m.Make(W, H, 32, False, 4) Then RaiseNumber 7
    r(2) = W: r(3) = H
    d.UseArea m, -X, -Y, VarPtr(r(0)), 1
    m.Sheet = False
    d.Grain = mDots
    d.FillColor X, Y, X + W, Y + H, &HFFFFFF
    b(0) = X: b(1) = Y: b(2) = X + W: b(3) = Y + H
    look = -1
    For i = 0 To Count - 1
        If Meet(mOps(i).Box, b) Then
            If mOps(i).Look <> look Then look = mOps(i).Look: Wear d, mLooks(look)
            Again d, mOps(i), i
        End If
    Next
    Set Replay = d
End Function

Private Sub Wear(ByVal D As GdiDc, L As PdfLook)
    D.Pick L.Pen
    D.Pick L.Brush
    D.Fore = L.Fore: D.Back = L.Back: D.Mode = L.Mode: D.Rop = L.Rop: D.FillMode = L.FillMode: D.Stretch = L.Stretch
    D.BrushOrigin L.BrushX, L.BrushY
    D.ClipTo L.Clip, 5
End Sub

' Draws it on another context.
Private Sub Again(ByVal D As GdiDc, O As PdfOp, ByVal Nr As Long)
    Dim x As Long, y As Long
    Select Case O.Kind
    Case OpLine
        x = O.A(0): y = O.A(1)
        If O.A(4) = 0 Then D.MoveTo x, y
        D.LineTo O.A(2), O.A(3)
    Case OpBox: D.Rectangle O.A(0), O.A(1), O.A(2), O.A(3)
    Case OpRound: D.RoundRect O.A(0), O.A(1), O.A(2), O.A(3), O.A(4), O.A(5)
    Case OpOval: D.Ellipse O.A(0), O.A(1), O.A(2), O.A(3)
    Case OpArc: D.Arc O.A(0), O.A(1), O.A(2), O.A(3), O.A(4), O.A(5), O.A(6), O.A(7), O.A(8)
    Case OpPath: D.DrawPath O.Path, O.A(8) = 1
    Case OpBrush: D.BrushBox O.A(0), O.A(1), O.A(2), O.A(3), O.Thing, O.Rop
    Case OpColor: D.FillColor O.A(0), O.A(1), O.A(2), O.A(3), O.Rop
    Case OpFocus: D.FocusFrame O.A(0), O.A(1), O.A(2), O.A(3)
    Case OpCopy: D.Blit O.A(0), O.A(1), O.A(2), O.A(3), Source(O), O.A(4), O.A(5), O.A(6), O.A(7), O.Rop, O.Count = 1
    Case OpBlend: D.Blend O.A(0), O.A(1), O.A(2), O.A(3), Source(O), O.A(8), O.A(9), O.A(6), O.A(7), O.Rop, O.Count = 1
    Case OpText: TextAgain D, O
    End Select
End Sub

' The pixels that were copied, where they were in their context.
Private Function Source(O As PdfOp) As GdiDc
    Dim r(0 To 3) As Long, m As GdiBitmap
    Set m = O.Thing
    Set Source = New GdiDc
    r(2) = m.Wide: r(3) = m.High
    Source.UseArea m, -O.A(8), -O.A(9), VarPtr(r(0)), 1
    m.Sheet = False
End Function

Private Sub TextAgain(ByVal D As GdiDc, O As PdfOp)
    Dim n As Letter, i As Long, g As GlyphPicture, none As GlyphPicture
    SysLockEnter FontLock
    For i = O.First To O.First + O.Count - 1
        MemCopy VarPtr(n), mLetters.At + i * CLngLng(LenB(n)), LenB(n)
        g = none
        With n.From
            Paint .Face, .Glyph, .EmX, .EmY, .Bolder, .Leaning <> 0, g
            If Not (g.Dots Or g.Colors) Then D.Glyph n.X + g.Left, n.Y - g.Top, g.Bits, g.Pitch, g.Wide, g.High
        End With
    Next
    SysLockLeave FontLock
End Sub

' For copying from the page.
Friend Function Shown(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long) As GdiDc
    Dim a(0 To 3) As Long, b(0 To 3) As Long
    a(0) = X: a(1) = Y: a(2) = X + W: a(3) = Y + H
    b(2) = mSize(2): b(3) = mSize(3)
    Cut a, b
    If a(0) >= a(2) Or a(1) >= a(3) Then a(0) = X: a(1) = Y: a(2) = X + 1: a(3) = Y + 1
    Set Shown = Replay(a(0), a(1), a(2) - a(0), a(3) - a(1), mOpCount)
End Function

' ---------------------------------------------------------------- onto the page

' Whatever is remembered and not on the page yet goes there; what PDF cannot do waits, as long as nothing else comes onto the same place.
Private Sub CatchUp()
    Dim i As Long, u(0 To 3) As Long
    For i = mDone To mOpCount - 1
        If Direct(mOps(i), mLooks(mOps(i).Look)) Then
            If mWait Then If Meet(mOps(i).Box, mPart) Then PutPicture i
            PutOp mOps(i), mLooks(mOps(i).Look)
        Else
            If mWait Then
                u(0) = mPart(0): u(1) = mPart(1): u(2) = mPart(2): u(3) = mPart(3)
                If mOps(i).Box(0) < u(0) Then u(0) = mOps(i).Box(0)
                If mOps(i).Box(1) < u(1) Then u(1) = mOps(i).Box(1)
                If mOps(i).Box(2) > u(2) Then u(2) = mOps(i).Box(2)
                If mOps(i).Box(3) > u(3) Then u(3) = mOps(i).Box(3)
                ' (together when that is not much more than both)
                If Area(u) > 1.5 * (Area(mPart) + Area(mOps(i).Box)) + 20000 Then PutPicture i
            End If
            If Not mWait Then
                u(0) = mOps(i).Box(0): u(1) = mOps(i).Box(1): u(2) = mOps(i).Box(2): u(3) = mOps(i).Box(3)
            End If
            mPart(0) = u(0): mPart(1) = u(1): mPart(2) = u(2): mPart(3) = u(3)
            mWait = True
        End If
    Next
    mDone = mOpCount
End Sub

Private Function Area(B() As Long) As Double
    Area = CDbl(B(2) - B(0)) * (B(3) - B(1))
End Function

' The waiting part of the page, as the first Count things make it, in pieces that do not need too much memory.
Private Sub PutPicture(ByVal Count As Long)
    Dim y As Long, h As Long, w As Long, m As GdiBitmap
    mWait = False
    Unclip
    w = mPart(2) - mPart(0)
    y = mPart(1)
    Do While y < mPart(3)
        h = 4000000 \ w + 1
        If h > mPart(3) - y Then h = mPart(3) - y
        Set m = Replay(mPart(0), y, w, h, Count).Map
        PlacePicture PictureOf(m, 255, False), mPart(0), y, w, h, False, False
        y = y + h
    Loop
End Sub

' Whether PDF can do it: where the drawing mode does not look at what is there.
Private Function Direct(O As PdfOp, L As PdfLook) As Boolean
    Dim b As GdiBrush
    Direct = True
    Select Case O.Kind
    Case OpColor, OpText, OpBlend
    Case OpCopy: Direct = O.Rop = 204 Or O.Rop = 51
    Case OpFocus: Direct = False
    Case OpBrush
        Set b = O.Thing
        If b.Style <> 1 Then Direct = Covers(O.Rop) And b.Style <> 3
    Case Else
        If L.Pen.Style <> 5 And Not Covers(L.Rop) Then Direct = False
        If (O.Kind <> OpLine And O.Kind <> OpArc And O.Kind <> OpPath Or O.A(8) <> 0) And L.Brush.Style <> 1 Then
            If Not Covers(L.Rop) Or L.Brush.Style = 3 Then Direct = False
        End If
    End Select
End Function

Private Function Covers(ByVal Rop As Long) As Boolean
    Covers = Rop = 13 Or Rop = 4 Or Rop = 1 Or Rop = 16 Or Rop = 11
End Function

' What a color becomes in such a mode.
Private Function Inked(ByVal Color As Long, ByVal Rop As Long) As Long
    Select Case Rop
    Case 1: Inked = 0
    Case 4: Inked = Color Xor &HFFFFFF
    Case 16: Inked = &HFFFFFF
    Case Else: Inked = Color
    End Select
End Function

Private Sub PutOp(O As PdfOp, L As PdfLook)
    Dim p As ByteList
    If mClipped < 0 Then
        Reclip O.Look
    ElseIf mClipped <> O.Look Then
        If SameClip(mLooks(mClipped).Clip, L.Clip) Then mClipped = O.Look Else Reclip O.Look
    End If
    Select Case O.Kind
    Case OpColor
        UseFill O.Rop
        Rect O.A(0), O.A(1), O.A(2) - O.A(0), O.A(3) - O.A(1)
        BytesText mOut, "f" & vbLf
    Case OpBrush
        RectInto p, O.A(0), O.A(1), O.A(2) - O.A(0), O.A(3) - O.A(1)
        PutFill p, O, L, O.Thing, O.Rop, 2, 1
    Case OpLine: PutLine O, L
    Case OpBox: PutBox O, L
    Case OpCopy: PutCopy O
    Case OpBlend: PutCopy O
    Case OpText: PutText O, L
    Case Else
        Select Case O.Kind
        Case OpPath: PathInto p, O.Path
        Case OpArc: ArcInto p, O, L
        Case Else: RoundInto p, O, L
        End Select
        If O.Kind = OpRound Or O.Kind = OpOval Or O.A(8) <> 0 Then PutFill p, O, L, L.Brush, L.Rop, L.Mode, IIf(O.Kind = OpPath, L.FillMode, 2)
        PutStroke p, L, 0
    End Select
    BytesFree p
End Sub

' ---------------------------------------------------------------- the state of the page

Private Sub FreshState()
    mClipped = -1: mFill = -1: mLine = -1: mPenWide = -1: mNarrow = 1
End Sub

Private Sub Unclip()
    BytesText mOut, "Q q" & vbLf
    FreshState
End Sub

Private Sub Reclip(ByVal Look As Long)
    Dim r As GdiRects, i As Long, a As LongLong
    If mClipped >= 0 Then If Not mLooks(mClipped).Clip Is Nothing Then Unclip
    mClipped = Look
    If mLooks(Look).Clip Is Nothing Then Exit Sub
    mLooks(Look).Clip.Give r
    For i = 0 To r.Count - 1
        a = r.At + i * 16^
        Rect MemLong(a), MemLong(a + 4), MemLong(a + 8) - MemLong(a), MemLong(a + 12) - MemLong(a + 4)
    Next
    If r.Count = 0 Then Rect 0, 0, 0, 0
    BytesText mOut, "W n" & vbLf
End Sub

Private Sub Rect(ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double)
    RectInto mOut, X, Y, W, H
End Sub

Private Sub RectInto(P As ByteList, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double)
    BytesNumber P, X
    BytesNumber P, Y
    BytesNumber P, W
    BytesNumber P, H
    BytesText P, "re "
End Sub

Private Sub UseFill(ByVal Color As Long)
    If Color = mFill Then Exit Sub
    mFill = Color
    ColorInto Color, "g ", "rg "
End Sub

Private Sub UseLine(ByVal Color As Long, ByVal Wide As Double)
    If Color <> mLine Then ColorInto Color, "G ", "RG "
    mLine = Color
    If Wide = mPenWide Then Exit Sub
    mPenWide = Wide
    BytesNumber mOut, Wide
    BytesText mOut, "w "
End Sub

Private Sub ColorInto(ByVal Color As Long, ByVal Gray As String, ByVal Rgb As String)
    Dim r As Long, g As Long, b As Long
    r = Color And 255: g = Color \ 256 And 255: b = Color \ 65536 And 255
    BytesNumber mOut, r / 255
    If r = g And g = b Then BytesText mOut, Gray: Exit Sub
    BytesNumber mOut, g / 255
    BytesNumber mOut, b / 255
    BytesText mOut, Rgb
End Sub

' ---------------------------------------------------------------- shapes. Lines go through the middle of dots.

Private Sub PointInto(P As ByteList, ByVal X As Double, ByVal Y As Double, ByVal What As String)
    BytesNumber P, X
    BytesNumber P, Y
    BytesText P, What
End Sub

Private Sub PathInto(P As ByteList, Path As GdiPath)
    Dim a As LongLong
    For a = Path.At To Path.At + (Path.Count - 1) * P_SIZE Step P_SIZE
        PointInto P, MemLong(a) / 16 + 0.5, MemLong(a + 4) / 16 + 0.5, IIf((MemLong(a + 8) And P_START) <> 0, "m ", "l ")
        If (MemLong(a + 8) And P_CLOSE) <> 0 Then BytesText P, "h "
    Next
End Sub

' The box that the line of a shape runs through (smaller for PS_INSIDEFRAME).
Private Sub Around(O As PdfOp, L As PdfLook, ByRef X As Double, ByRef Y As Double, ByRef W As Double, ByRef H As Double)
    Dim d As Double
    If L.Pen.Style = 6 And L.Pen.Wide > 1 Then d = L.Pen.Wide / 2
    X = O.A(0) + 0.5 + d: Y = O.A(1) + 0.5 + d
    W = O.A(2) - O.A(0) - 1 - 2 * d: H = O.A(3) - O.A(1) - 1 - 2 * d
    If W < 0 Then W = 0
    If H < 0 Then H = 0
End Sub

' A box with round corners, or an ellipse.
Private Sub RoundInto(P As ByteList, O As PdfOp, L As PdfLook)
    Dim x As Double, y As Double, w As Double, h As Double, a As Double, b As Double, i As Double, k As Double
    Around O, L, x, y, w, h
    a = w / 2: b = h / 2
    If O.Kind = OpRound Then
        If O.A(4) / 2 < a Then a = O.A(4) / 2
        If O.A(5) / 2 < b Then b = O.A(5) / 2
    End If
    i = a * (1 - BOW): k = b * (1 - BOW)
    PointInto P, x + w, y + b, "m "
    If b * 2 < h Then PointInto P, x + w, y + h - b, "l "
    CurveInto P, x + w, y + h - k, x + w - i, y + h, x + w - a, y + h
    If a * 2 < w Then PointInto P, x + a, y + h, "l "
    CurveInto P, x + i, y + h, x, y + h - k, x, y + h - b
    If b * 2 < h Then PointInto P, x, y + b, "l "
    CurveInto P, x, y + k, x + i, y, x + a, y
    If a * 2 < w Then PointInto P, x + w - a, y, "l "
    CurveInto P, x + w - i, y, x + w, y + k, x + w, y + b
    BytesText P, "h "
End Sub

Private Sub CurveInto(P As ByteList, ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double, ByVal X As Double, ByVal Y As Double)
    PointInto P, X1, Y1, ""
    PointInto P, X2, Y2, ""
    PointInto P, X, Y, "c "
End Sub

' A part of an ellipse, against the clock from the first line to the second one, each through the middle.
Private Sub ArcInto(P As ByteList, O As PdfOp, L As PdfLook)
    Dim x As Double, y As Double, w As Double, h As Double, a As Double, sweep As Double, n As Long, i As Long, k As Double, c As Double, s As Double
    Const TURN As Double = 6.28318530717959
    Around O, L, x, y, w, h
    w = w / 2: h = h / 2: x = x + w: y = y + h
    a = AngleOf(O.A(4) + 0.5 - x, O.A(5) + 0.5 - y, w, h)
    sweep = AngleOf(O.A(6) + 0.5 - x, O.A(7) + 0.5 - y, w, h) - a
    If sweep <= 0 Then sweep = sweep + TURN
    n = Int(sweep / (TURN / 4)) + 1
    sweep = sweep / n
    k = 4 / 3 * Tan(sweep / 4)
    c = Cos(a): s = Sin(a)
    PointInto P, x + w * c, y - h * s, "m "
    For i = 1 To n
        a = a + sweep
        CurveInto P, x + w * (c - k * s), y - h * (s + k * c), x + w * (Cos(a) + k * Sin(a)), y - h * (Sin(a) - k * Cos(a)), x + w * Cos(a), y - h * Sin(a)
        c = Cos(a): s = Sin(a)
    Next
    If O.A(8) = 1 Then PointInto P, x, y, "l "
    If O.A(8) <> 0 Then BytesText P, "h "
End Sub

Private Function AngleOf(ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double) As Double
    If W > 0 Then X = X / W
    If H > 0 Then Y = -Y / H
    If X = 0 Then
        AngleOf = Sgn(Y) * 1.5707963267949
    Else
        AngleOf = Atn(Y / X)
        If X < 0 Then AngleOf = AngleOf + 3.14159265358979
    End If
End Function

' Fills shape P. FillMode: 1 what lies within an even number of its lines stays free.
Private Sub PutFill(P As ByteList, O As PdfOp, L As PdfLook, ByVal B As GdiBrush, ByVal Rop As Long, ByVal Mode As Long, ByVal FillMode As Long)
    Dim how As String
    how = IIf(FillMode = 1, "*", "")
    If B.Style = 1 Or Rop = 11 Then Exit Sub
    If B.Style = 0 Or Mode = 2 Then
        UseFill Inked(IIf(B.Style = 0, B.Color, L.Back), Rop)
        BytesCopy mOut, P.At, P.Count
        BytesText mOut, "f" & how & vbLf
    End If
    If B.Style <> 2 Then Exit Sub
    UseLine Inked(B.Color, Rop), mDots
    BytesText mOut, "q 0 J "
    BytesCopy mOut, P.At, P.Count
    BytesText mOut, "W" & how & " n "
    PutHatch B, O, L
    BytesText mOut, "S Q" & vbLf
End Sub

' The lines of a hatched brush over the box of O: every 8 pixels of a screen, one wide.
Private Sub PutHatch(ByVal B As GdiBrush, O As PdfOp, L As PdfLook)
    Dim cell As Long, x As Double, y As Double, x1 As Long, y1 As Long, x2 As Long, y2 As Long, rows As Long, columns As Long
    cell = 8 * mDots
    x1 = O.Box(0): y1 = O.Box(1): x2 = O.Box(2): y2 = O.Box(3)
    rows = B.HatchRow(3): columns = B.HatchRow(0)
    If rows = 255 Then                                     ' HS_HORIZONTAL, HS_CROSS
        For y = First(y1, L.BrushY + 3.5 * mDots, cell) To y2 + mDots Step cell
            PointInto mOut, x1, y, "m "
            PointInto mOut, x2, y, "l "
        Next
    End If
    If columns = 8 Then                                    ' HS_VERTICAL, HS_CROSS
        For x = First(x1, L.BrushX + 4.5 * mDots, cell) To x2 + mDots Step cell
            PointInto mOut, x, y1, "m "
            PointInto mOut, x, y2, "l "
        Next
    End If
    If (columns And 129) = 0 Then Exit Sub
    BytesNumber mOut, mDots * 0.7
    BytesText mOut, "w "
    If (columns And 128) <> 0 Then                         ' HS_FDIAGONAL, HS_DIAGCROSS: down to the right
        For x = First(x1 - (y2 - y1), CDbl(L.BrushX) - L.BrushY + y1, cell) To x2 + mDots Step cell
            PointInto mOut, x, y1, "m "
            PointInto mOut, x + (y2 - y1), y2, "l "
        Next
    End If
    If (columns And 1) <> 0 Then                           ' HS_BDIAGONAL, HS_DIAGCROSS: up to the right
        For x = First(x1, CDbl(L.BrushX) + L.BrushY - y1, cell) To x2 + (y2 - y1) + mDots Step cell
            PointInto mOut, x, y1, "m "
            PointInto mOut, x - (y2 - y1), y2, "l "
        Next
    End If
End Sub

' The first of the places From, From + Cell ... (and before) that is near V.
Private Function First(ByVal V As Double, ByVal From As Double, ByVal Cell As Long) As Double
    First = From + Int((V - From) / Cell) * Cell
End Function

' Draws the lines of shape P. Phase: how far the dashes are.
Private Sub PutStroke(P As ByteList, L As PdfLook, ByVal Phase As Long)
    Dim wide As Double, k As Variant, unit As Long
    If L.Pen.Style = 5 Or L.Rop = 11 Then Exit Sub
    wide = IIf(L.Pen.Wide > 1, L.Pen.Wide, THIN)
    If L.Pen.Style >= 1 And L.Pen.Style <= 4 And L.Pen.Wide <= 1 Then
        If L.Mode = 2 Then
            UseLine Inked(L.Back, L.Rop), THIN
            BytesCopy mOut, P.At, P.Count
            BytesText mOut, "S" & vbLf
        End If
        unit = 3 * mDots
        BytesText mOut, "["
        For Each k In Split(Choose(L.Pen.Style, "6 2", "1 1", "3 2 1 2", "3 1 1 1 1 1"), " ")
            BytesNumber mOut, Val(k) * unit
        Next
        BytesText mOut, "]" & (Phase Mod (8 * unit)) & " d 0 J" & vbLf
    End If
    UseLine Inked(L.Pen.Color, L.Rop), wide
    BytesCopy mOut, P.At, P.Count
    BytesText mOut, "S" & vbLf
    If unit > 0 Then BytesText mOut, "[]0 d 1 J" & vbLf
End Sub

Private Sub PutLine(O As PdfOp, L As PdfLook)
    Dim p As ByteList, x As Long, y As Long, w As Long, h As Long
    If L.Pen.Wide <= 1 Then
        If O.A(0) = O.A(2) And O.A(1) = O.A(3) Then Exit Sub
        If (O.A(0) = O.A(2) Or O.A(1) = O.A(3)) And (L.Pen.Style = 0 Or L.Pen.Style = 6) Then
            ' the dots from the first to the one before the last
            If L.Rop = 11 Then Exit Sub
            x = O.A(0): y = O.A(1): w = O.A(2) - x: h = O.A(3) - y
            If w < 0 Then x = x + w + 1: w = -w
            If h < 0 Then y = y + h + 1: h = -h
            UseFill Inked(L.Pen.Color, L.Rop)
            Rect x + IIf(w = 0, (1 - THIN) / 2, 0), y + IIf(h = 0, (1 - THIN) / 2, 0), IIf(w = 0, THIN, w), IIf(h = 0, THIN, h)
            BytesText mOut, "f" & vbLf
            Exit Sub
        End If
    End If
    PointInto p, O.A(0) + 0.5, O.A(1) + 0.5, "m "
    PointInto p, O.A(2) + 0.5, O.A(3) + 0.5, "l "
    PutStroke p, L, O.A(4)
    BytesFree p
End Sub

' A box: its lines have sharp corners, the brush fills what is inside of them.
Private Sub PutBox(O As PdfOp, L As PdfLook)
    Dim p As ByteList, x As Double, y As Double, w As Double, h As Double, d As Double, f As ByteList, style As Long
    style = L.Pen.Style
    d = IIf(L.Pen.Wide > 1, L.Pen.Wide, THIN)
    Around O, L, x, y, w, h
    If style = 5 Then
        RectInto f, O.A(0), O.A(1), O.A(2) - O.A(0) - 1, O.A(3) - O.A(1) - 1
        PutFill f, O, L, L.Brush, L.Rop, L.Mode, 2
    Else
        If w > d And h > d Then
            RectInto f, x + d / 2, y + d / 2, w - d, h - d
            PutFill f, O, L, L.Brush, L.Rop, L.Mode, 2
        End If
        If style >= 1 And style <= 4 And d = THIN Then
            ' (dashes: from the right upper corner to the left, as GDI goes)
            PointInto p, x + w, y, "m "
            PointInto p, x, y, "l "
            PointInto p, x, y + h, "l "
            PointInto p, x + w, y + h, "l h "
            PutStroke p, L, 0
        ElseIf L.Rop <> 11 Then
            UseFill Inked(L.Pen.Color, L.Rop)
            Rect x - d / 2, y - d / 2, w + d, h + d
            If w > d And h > d Then BytesCopy mOut, f.At, f.Count
            BytesText mOut, "f*" & vbLf
        End If
    End If
    BytesFree p
    BytesFree f
End Sub

' ---------------------------------------------------------------- pictures

' The name of a picture in the file; the same one is there only once.
Private Function PictureOf(ByVal M As GdiBitmap, ByVal Alpha As Long, ByVal Own As Boolean) As String
    Dim key As String, i As Long
    key = PictureKey(M) & " " & Alpha & " " & Own
    For i = 0 To mPictureCount - 1
        If mPictures(i).Key = key Then PictureOf = "/I" & mPictures(i).Id: Exit Function
    Next
    If i > UBound(mPictures) Then ReDim Preserve mPictures(0 To i * 2)
    mPictures(i).Key = key
    mPictures(i).Id = WritePicture(mFile, M, Alpha, Own)
    mPictureCount = i + 1
    PictureOf = "/I" & mPictures(i).Id
    mNames = mNames & PictureOf & " " & mPictures(i).Id & " 0 R"
End Function

Private Sub PlacePicture(ByVal Name As String, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double, ByVal TurnX As Boolean, ByVal TurnY As Boolean)
    BytesText mOut, "q "
    BytesNumber mOut, IIf(TurnX, -W, W)
    BytesText mOut, "0 0 "
    BytesNumber mOut, IIf(TurnY, H, -H)
    BytesNumber mOut, IIf(TurnX, X + W, X)
    BytesNumber mOut, IIf(TurnY, Y, Y + H)
    BytesText mOut, "cm " & Name & " Do Q" & vbLf
End Sub

Private Sub PutCopy(O As PdfOp)
    Dim m As GdiBitmap, d As GdiDc, x As Double, y As Double, w As Double, h As Double, tx As Boolean, ty As Boolean
    Set m = O.Thing
    tx = PlaceOf(O.A(0), O.A(2), O.A(4), O.A(6), O.A(8), m.Wide, x, w)
    ty = PlaceOf(O.A(1), O.A(3), O.A(5), O.A(7), O.A(9), m.High, y, h)
    If O.Kind = OpBlend Then
        PlacePicture PictureOf(m, O.Rop, O.Count = 1), x, y, w, h, False, False
    Else
        If O.Rop = 51 Then
            ' NOTSRCCOPY
            Set m = m.Copy()
            Set d = New GdiDc
            d.UseBitmap m
            d.PatternBox 0, 0, m.Wide, m.High, 85
        End If
        PlacePicture PictureOf(m, 255, False), x, y, w, h, tx, ty
    End If
End Sub

' Where the N pixels from P on of the source go, when its M from S on fill the W dots from X on. True: the first one is the last there.
Private Function PlaceOf(ByVal X As Long, ByVal W As Long, ByVal S As Long, ByVal M As Long, ByVal P As Long, ByVal N As Long, ByRef At As Double, ByRef Wide As Double) As Boolean
    Dim k As Double
    PlaceOf = (W < 0) <> (M < 0)
    If W < 0 Then X = X + W + 1: W = -W
    If M < 0 Then S = S + M + 1: M = -M
    k = W / M
    Wide = N * k
    If PlaceOf Then At = X + W - (P - S + N) * k Else At = X + (P - S) * k
End Function

' ---------------------------------------------------------------- text

Private Sub PutText(O As PdfOp, L As PdfLook)
    Dim n As Letter, i As Long, c As Long, font As Long, wide As Long, size As Double, narrow As Double, x As Double
    Dim k As Long, f As Long, was As Letter, open_ As Boolean
    UseFill L.Fore
    BytesText mOut, "BT" & vbLf
    SysLockEnter FontLock
    For i = O.First To O.First + O.Count - 1
        MemCopy VarPtr(n), mLetters.At + i * CLngLng(LenB(n)), LenB(n)
        c = mFonts.LetterOf(n.From, mFile, f, wide)
        If Not open_ Or f <> font Or n.Y <> was.Y Or n.From.EmX <> was.From.EmX Or n.From.EmY <> was.From.EmY Then
            If open_ Then BytesText mOut, ">]TJ" & vbLf
            size = n.From.EmY / 64: narrow = n.From.EmX / n.From.EmY
            If f <> font Or n.From.EmY <> was.From.EmY Then
                BytesText mOut, "/F" & f & " "
                BytesNumber mOut, size
                BytesText mOut, "Tf "
            End If
            If narrow <> mNarrow Then
                BytesNumber mOut, narrow * 100
                BytesText mOut, "Tz "
                mNarrow = narrow
            End If
            BytesText mOut, "1 0 0 -1 "
            PointInto mOut, n.X, n.Y, "Tm [<"
            open_ = True: font = f: was = n: x = n.X
        End If
        ' the letters stand on whole dots, the font's own steps are a little different
        k = Int((x - n.X) / (size * narrow) * 1000 + 0.5)
        If k <> 0 Then
            BytesText mOut, ">" & k & "<"
            x = x - k * size * narrow / 1000
        End If
        BytesText mOut, Right$("000" & Hex$(c), 4)
        x = x + wide * size * narrow / 1000
    Next
    SysLockLeave FontLock
    If open_ Then BytesText mOut, ">]TJ" & vbLf
    BytesText mOut, "ET" & vbLf
End Sub
