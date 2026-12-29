VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PrintQueue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What the print server says of a printer, and what follows from it: its papers, bins and choices with Windows' numbers, the settings (a DEVMODEW)
' it has or can do, and the words for them in a job. An object of this class does not change once it is loaded, so threads can share it.
Option Explicit

Private Type Paper
    Id As Long                    ' Windows' number (DMPAPER_...), from 257 on for one that has none
    Word As String                ' the server's name for it
    Wide As Long                  ' hundredths of a millimeter
    Tall As Long
    Edge(0 To 3) As Long          ' what cannot be printed on: left, top, right, bottom
End Type

Private Type PaperBin
    Id As Long
    Word As String
End Type

' A DEVMODEW's fields that are used here, and its size.
Private Const DM_FIELDS As Long = 72
Private Const DM_SIDE As Long = 76
Private Const DM_PAPER As Long = 78
Private Const DM_TALL As Long = 80
Private Const DM_WIDE As Long = 82
Private Const DM_ZOOM As Long = 84
Private Const DM_COPIES As Long = 86
Private Const DM_BIN As Long = 88
Private Const DM_QUALITY As Long = 90
Private Const DM_COLOR As Long = 92
Private Const DM_DUPLEX As Long = 94
Private Const DM_DOWN As Long = 96
Private Const DM_COLLATE As Long = 100
Private Const DM_SIZE As Long = 220

' Windows' numbers of papers and the names that the standard PWG 5101.1 has for them; their sizes are in the names.
Private Const PAPERS As String = "1:na_letter_8.5x11in 3:na_ledger_11x17in 5:na_legal_8.5x14in 6:na_invoice_5.5x8.5in 7:na_executive_7.25x10.5in " & _
    "8:iso_a3_297x420mm 9:iso_a4_210x297mm 11:iso_a5_148x210mm 12:jis_b4_257x364mm 13:jis_b5_182x257mm 14:na_foolscap_8.5x13in 15:na_quarto_8.5x10.83in " & _
    "16:na_10x14_10x14in 19:na_number-9_3.875x8.875in 20:na_number-10_4.125x9.5in 21:na_number-11_4.5x10.375in 22:na_number-12_4.75x11in " & _
    "23:na_number-14_5x11.5in 24:na_c_17x22in 25:na_d_22x34in 26:na_e_34x44in 27:iso_dl_110x220mm 28:iso_c5_162x229mm 29:iso_c3_324x458mm " & _
    "30:iso_c4_229x324mm 31:iso_c6_114x162mm 32:iso_c6c5_114x229mm 33:iso_b4_250x353mm 34:iso_b5_176x250mm 35:iso_b6_125x176mm 36:om_italian_110x230mm " & _
    "37:na_monarch_3.875x7.5in 38:na_personal_3.625x6.5in 39:na_fanfold-us_11x14.875in 40:na_fanfold-eur_8.5x12in 43:jpn_hagaki_100x148mm " & _
    "44:na_9x11_9x11in 45:na_10x11_10x11in 46:na_10x15_10x15in 47:om_invite_220x220mm 50:na_letter-extra_9.5x12in 51:na_legal-extra_9.5x15in " & _
    "53:iso_a4-extra_235.5x322.3mm 59:na_letter-plus_8.5x12.69in 63:iso_a3-extra_322x445mm 64:iso_a5-extra_174x235mm 65:iso_b5-extra_201x276mm " & _
    "66:iso_a2_420x594mm 69:jpn_oufuku_148x200mm 70:iso_a6_105x148mm 71:jpn_kaku2_240x332mm 72:jpn_kaku3_216x277mm 73:jpn_chou3_120x235mm " & _
    "74:jpn_chou4_90x205mm 88:jis_b6_128x182mm 91:jpn_you4_105x235mm"

' The same for bins (DMBIN_...).
Private Const BINS As String = "1:top 2:bottom 3:middle 4:manual 5:envelope 7:auto 8:tractor 9:small-capacity 10:large-format 11:large-capacity 14:cassette"

Private mName As String
Private mModel As String
Private mUri As String
Private mWhen As LongLong         ' SysMilliseconds when it was asked for
Private mPapers() As Paper
Private mPaperCount As Long
Private mFirst As Long            ' the paper it has by default
Private mAnySize As Boolean       ' papers of any size between
Private mLow(0 To 1) As Long
Private mHigh(0 To 1) As Long
Private mBins() As PaperBin
Private mBinCount As Long
Private mBin As Long
Private mDpi() As Long            ' its resolutions: across, down
Private mDpiCount As Long
Private mDpiX As Long             ' the usual one
Private mDpiY As Long
Private mMost As Long             ' copies
Private mCopies As Long
Private mColorful As Boolean
Private mColor As Long
Private mBothSides As Boolean
Private mSides As Long
Private mSide As Long             ' orientation
Private mGrades As Long           ' a bit for each print-quality it has: 8 draft, 16 normal, 32 high
Private mGrade As Long
Private mCollates As Boolean
Private mUnscaled As Boolean      ' it can be told to leave the size of the page as it is
Private mOwn As String            ' the user's settings for it (lpoptions), each with a blank before and after it

Public Property Get Name() As String
    Name = mName
End Property

Public Property Get Model() As String
    Model = mModel
End Property

Public Property Get Uri() As String
    Uri = mUri
End Property

Public Property Get Age() As LongLong
    Age = SysMilliseconds() - mWhen
End Property

' ---------------------------------------------------------------- asking the server

' QueueName: as CUPS knows it. Own: the user's settings.
Public Function Load(ByVal QueueName As String, ByVal Own As String) As Boolean
    Dim b As ByteList, r As IppReply, w As Variant, first As Boolean
    mName = QueueName: mOwn = " " & Own & " "
    IppStart b, 11                                         ' Get-Printer-Attributes
    IppText b, &H45, "printer-uri", IppUri(QueueName)
    IppText b, &H42, "requesting-user-name", IppUser()
    first = True
    For Each w In Split("printer-make-and-model device-uri media-supported media-default media-col-default media-col-database " & _
        "media-left-margin-supported media-top-margin-supported media-right-margin-supported media-bottom-margin-supported " & _
        "media-source-supported sides-supported sides-default printer-resolution-supported printer-resolution-default copies-supported copies-default " & _
        "color-supported print-color-mode-supported print-quality-supported print-quality-default multiple-document-handling-supported print-scaling-supported", " ")
        IppText b, &H44, IIf(first, "requested-attributes", ""), w
        first = False
    Next
    If IppAsk(b, IppPath(QueueName), -1, 0, r) Then
        If r.Status < 256 Then Take r: Load = True
    End If
    IppFree r
    BytesFree b
    mWhen = SysMilliseconds()
End Function

Private Sub Take(R As IppReply)
    Dim i As Long, s As String
    mModel = IppWord(R, IppFind(R, "printer-make-and-model"))
    mUri = IppWord(R, IppFind(R, "device-uri"))
    TakePapers R
    TakeBins R
    TakeDots R
    mMost = IppLong(R, IppFind(R, "copies-supported"), 1, 1)
    If mMost < 1 Then mMost = IppLong(R, IppFind(R, "copies-supported"), 1)
    If mMost > 32767 Then mMost = 32767
    mCopies = Held(Wish("copies", IppLong(R, IppFind(R, "copies-default"), 1)), 1, mMost)
    mColorful = IppLong(R, IppFind(R, "color-supported")) <> 0 Or IppHas(R, "print-color-mode-supported", "color")
    ' (print-color-mode-default says monochrome of every printer)
    mColor = IIf(mColorful And WishText("print-color-mode") <> "monochrome", 2, 1)
    mBothSides = IppHas(R, "sides-supported", "two-sided-long-edge")
    s = WishText("sides")
    If s = "" Then s = IppWord(R, IppFind(R, "sides-default"))
    mSides = 1
    If mBothSides And s = "two-sided-long-edge" Then mSides = 2
    If mBothSides And s = "two-sided-short-edge" Then mSides = 3
    mSide = 1
    If Wish("orientation-requested", 3) = 4 Or WishText("landscape") = "true" Then mSide = 2
    For i = 0 To R.Count - 1
        If R.Items(i).Name = "print-quality-supported" Then mGrades = mGrades Or ShiftLeft(1, IppLong(R, i) And 7)
    Next
    mGrade = Wish("print-quality", 0)
    mCollates = IppHas(R, "multiple-document-handling-supported", "separate-documents-collated-copies")
    mUnscaled = IppHas(R, "print-scaling-supported", "none")
End Sub

' What the user has set with lpoptions, "" when nothing.
Private Function WishText(ByVal What As String) As String
    Dim i As Long, k As Long
    i = InStr(mOwn, " " & What & "=")
    If i = 0 Then
        If InStr(mOwn, " " & What & " ") > 0 Then WishText = "true"
        Exit Function
    End If
    i = i + Len(What) + 2
    k = InStr(i, mOwn, " ")
    WishText = Replace(Replace(Mid$(mOwn, i, k - i), "'", ""), """", "")
End Function

Private Function Wish(ByVal What As String, ByVal Otherwise As Long) As Long
    Dim s As String
    s = WishText(What)
    If s = "" Then Wish = Otherwise Else Wish = Held(Val(s), 0, 32767)
End Function

Private Function Held(ByVal V As Double, ByVal Low As Long, ByVal High As Long) As Double
    If V < Low Then V = Low
    If V > High Then V = High
    Held = V
End Function

' ---------------------------------------------------------------- papers

' The size at the end of a paper's name, as in iso_a4_210x297mm, in hundredths of a millimeter. False: there is none.
Private Function SizeIn(ByVal Word As String, ByRef Wide As Long, ByRef Tall As Long) As Boolean
    Dim s As String, i As Long, unit As Double
    s = Mid$(Word, InStrRev(Word, "_") + 1)
    unit = IIf(Right$(s, 2) = "in", 2540, 100)
    If Right$(s, 2) <> "in" And Right$(s, 2) <> "mm" Then Exit Function
    i = InStr(s, "x")
    If i < 2 Then Exit Function
    Wide = Int(Held(Val(Left$(s, i - 1)), 0, 100000) * unit + 0.5): Tall = Int(Held(Val(Mid$(s, i + 1)), 0, 100000) * unit + 0.5)
    SizeIn = Wide > 0 And Tall > 0
End Function

Private Function SameSize(ByVal W1 As Long, ByVal T1 As Long, ByVal W2 As Long, ByVal T2 As Long, ByVal Far As Long) As Boolean
    SameSize = Abs(W1 - W2) <= Far And Abs(T1 - T2) <= Far
End Function

Private Sub TakePapers(R As IppReply)
    Dim i As Long, s As String, w As Long, t As Long, m(0 To 3) As Long, words As Long, usual As String
    ' the edges of every paper of which it says nothing else: the widest
    For i = 0 To R.Count - 1
        For t = 0 To 3
            If R.Items(i).Name = "media-" & Choose(t + 1, "left", "top", "right", "bottom") & "-margin-supported" Then
                If IppLong(R, i) > m(t) Then m(t) = IppLong(R, i)
            End If
        Next
    Next
    ReDim mPapers(0 To 15)
    For i = 0 To R.Count - 1
        If R.Items(i).Name = "media-supported" Then
            s = IppWord(R, i)
            If SizeIn(s, w, t) Then
                If Left$(s, 11) = "custom_min_" Then
                    mLow(0) = w: mLow(1) = t
                ElseIf Left$(s, 11) = "custom_max_" Then
                    mHigh(0) = w: mHigh(1) = t
                Else
                    AddPaper s, w, t, m
                End If
            End If
        End If
    Next
    mAnySize = mHigh(0) > 0
    ' the edges that go with each paper; the narrow ones of borderless papers of the same size are left out
    Dim e(0 To 3) As Long, name As String, last As Long
    last = -1: w = 0
    For i = 0 To R.Count
        name = ""
        If i < R.Count Then name = R.Items(i).Name
        If Left$(name, 19) = "media-col-database/" Then
            If R.Items(i).Nr <> last Then Edges w, t, e: w = 0: last = R.Items(i).Nr
            Select Case Mid$(name, 20)
            Case "media-size/x-dimension": w = IppLong(R, i)
            Case "media-size/y-dimension": t = IppLong(R, i)
            Case "media-left-margin": e(0) = IppLong(R, i)
            Case "media-top-margin": e(1) = IppLong(R, i)
            Case "media-right-margin": e(2) = IppLong(R, i)
            Case "media-bottom-margin": e(3) = IppLong(R, i)
            End Select
        ElseIf i = R.Count Then
            Edges w, t, e
        End If
    Next
    usual = WishText("media")
    If InStr(usual, ",") > 0 Then usual = Left$(usual, InStr(usual, ",") - 1)
    If usual = "" Then usual = WishText("PageSize")
    ' a printer that says nothing of paper: that of the country
    If mPaperCount = 0 Then
        s = "iso_a4_210x297mm"
        For w = 1 To 3
            name = SysEnvironment(Choose(w, "LC_ALL", "LC_PAPER", "LANG"))
            If name <> "" Then
                If InStr("_US_CA_MX_PH_CL_CO_VE_CR_GT_NI_PA_PR_SV_", UCase$(Mid$(name, 3, 3)) & "_") > 0 Then s = "na_letter_8.5x11in"
                Exit For
            End If
        Next
        SizeIn s, w, t
        AddPaper s, w, t, m
    End If
    mFirst = PaperNamed(usual)
    If mFirst < 0 Then mFirst = PaperNamed(IppWord(R, IppFind(R, "media-default")))
    If mFirst < 0 Then mFirst = PaperSized(IppLong(R, IppFind(R, "media-col-default/media-size/x-dimension")), IppLong(R, IppFind(R, "media-col-default/media-size/y-dimension")))
    If mFirst < 0 Then mFirst = 0
End Sub

' The paper with a name like iso_a4_210x297mm or A4, or of the size in it; -1: none.
Private Function PaperNamed(ByVal Word As String) As Long
    Dim i As Long, w As Long, t As Long
    PaperNamed = -1
    If Word = "" Then Exit Function
    For i = 0 To mPaperCount - 1
        If LCase$(mPapers(i).Word) = LCase$(Word) Or InStr(1, mPapers(i).Word, "_" & Word & "_", vbTextCompare) > 0 Then PaperNamed = i: Exit Function
    Next
    If SizeIn(Word, w, t) Then PaperNamed = PaperSized(w, t)
End Function

Private Function PaperSized(ByVal Wide As Long, ByVal Tall As Long) As Long
    Dim i As Long
    For i = 0 To mPaperCount - 1
        If SameSize(mPapers(i).Wide, mPapers(i).Tall, Wide, Tall, 50) Then PaperSized = i: Exit Function
    Next
    PaperSized = -1
End Function

Private Sub AddPaper(ByVal Word As String, ByVal Wide As Long, ByVal Tall As Long, Edge() As Long)
    Dim i As Long, k As Long, w As Variant, x As Long, y As Long
    For i = 0 To mPaperCount - 1
        If SameSize(mPapers(i).Wide, mPapers(i).Tall, Wide, Tall, 20) Then Exit Sub       ' (the borderless kind of one that it has)
    Next
    If mPaperCount > UBound(mPapers) Then ReDim Preserve mPapers(0 To mPaperCount * 2)
    With mPapers(mPaperCount)
        .Id = 257 + mPaperCount: .Word = Word: .Wide = Wide: .Tall = Tall
        For k = 0 To 3: .Edge(k) = Edge(k): Next
        For Each w In Split(PAPERS, " ")
            If SizeIn(w, x, y) Then If SameSize(x, y, Wide, Tall, 50) Then .Id = Val(w): Exit For
        Next
    End With
    mPaperCount = mPaperCount + 1
End Sub

Private Sub Edges(ByVal Wide As Long, ByVal Tall As Long, E() As Long)
    Dim i As Long, k As Long
    If Wide = 0 Or (E(0) = 0 And E(1) = 0 And E(2) = 0 And E(3) = 0) Then Exit Sub
    For i = 0 To mPaperCount - 1
        If SameSize(mPapers(i).Wide, mPapers(i).Tall, Wide, Tall, 50) Then
            For k = 0 To 3: mPapers(i).Edge(k) = E(k): Next
            Exit Sub
        End If
    Next
End Sub

Private Function PaperOf(ByVal Id As Long) As Long
    Dim i As Long
    For i = 0 To mPaperCount - 1
        If mPapers(i).Id = Id Then PaperOf = i: Exit Function
    Next
    PaperOf = -1
End Function

' ---------------------------------------------------------------- bins and dots

Private Sub TakeBins(R As IppReply)
    Dim i As Long, s As String, w As Variant, usual As String
    ReDim mBins(0 To 15)
    For i = 0 To R.Count - 1
        If R.Items(i).Name = "media-source-supported" Then
            s = IppWord(R, i)
            If s <> "" Then
                If mBinCount > UBound(mBins) Then ReDim Preserve mBins(0 To mBinCount * 2)
                mBins(mBinCount).Id = 257 + mBinCount: mBins(mBinCount).Word = s
                For Each w In Split(BINS, " ")
                    If Mid$(w, InStr(w, ":") + 1) = s Then mBins(mBinCount).Id = Val(w)
                Next
                mBinCount = mBinCount + 1
            End If
        End If
    Next
    mBin = IIf(mBinCount = 0, 15, 7)                       ' DMBIN_FORMSOURCE, DMBIN_AUTO
    usual = WishText("media-source")
    For i = 0 To mBinCount - 1
        If mBins(i).Word = usual Then mBin = mBins(i).Id
    Next
End Sub

Private Sub TakeDots(R As IppReply)
    Dim i As Long, x As Long, y As Long, s As String
    ReDim mDpi(0 To 1, 0 To 15)
    For i = 0 To R.Count - 1
        If R.Items(i).Name = "printer-resolution-supported" Then AddDots IppDpi(R, i, 0), IppDpi(R, i, 1)
    Next
    i = IppFind(R, "printer-resolution-default")
    x = IppDpi(R, i, 0): y = IppDpi(R, i, 1)
    s = WishText("printer-resolution")
    If s = "" Then s = WishText("Resolution")
    If Val(s) > 0 Then
        x = Held(Val(s), 1, 9600): y = x
        If InStr(s, "x") > 0 Then y = Held(Val(Mid$(s, InStr(s, "x") + 1)), 1, 9600)
    End If
    If x < 1 Or y < 1 Then
        If mDpiCount > 0 Then x = mDpi(0, 0): y = mDpi(1, 0) Else x = 300: y = 300
    End If
    mDpiX = x: mDpiY = y
    AddDots x, y
End Sub

Private Sub AddDots(ByVal X As Long, ByVal Y As Long)
    Dim i As Long
    If X < 1 Or Y < 1 Or X > 9600 Or Y > 9600 Then Exit Sub
    For i = 0 To mDpiCount - 1
        If mDpi(0, i) = X And mDpi(1, i) = Y Then Exit Sub
    Next
    If mDpiCount > UBound(mDpi, 2) Then ReDim Preserve mDpi(0 To 1, 0 To mDpiCount * 2)
    mDpi(0, mDpiCount) = X: mDpi(1, mDpiCount) = Y
    mDpiCount = mDpiCount + 1
End Sub

' ---------------------------------------------------------------- the settings

Private Sub Put2(ByVal P As LongLong, ByVal At As Long, ByVal Value As Long)
    MemInteger(P + At) = Value
End Sub

' The settings it has for the user; Merge: those in S as far as it can do them, the others as it has them.
Public Sub Settle(S() As Byte, ByVal Merge As Boolean)
    Dim g(0 To 15) As Long, i As Long, p As LongLong, n As Long, w As Long, t As Long
    ' (in the order of the fields from DM_SIDE on, two bytes each)
    If Merge Then
        p = VarPtr(S(0))
        For i = 0 To 12: g(i) = MemInteger(p + DM_SIDE + i * 2): Next
    End If
    ReDim S(0 To DM_SIZE - 1)
    p = VarPtr(S(0))
    For i = 0 To Len(mName) - 1
        If i < 31 Then Put2 p, i * 2, MemInteger(StrPtr(mName) + i * 2)
    Next
    Put2 p, 64, &H401: Put2 p, 66, &H401: Put2 p, 68, DM_SIZE
    MemLong(p + DM_FIELDS) = &HBF1F
    ' orientation, paper
    Put2 p, DM_SIDE, IIf(g(0) = 1 Or g(0) = 2, g(0), mSide)
    n = -1
    If Merge Then
        n = PaperOf(g(1) And 65535)
        If n < 0 And (g(1) And 65535) = 256 And g(2) > 0 And g(3) > 0 Then
            ' a size: that of a paper it has, or any it can take
            t = g(2) * 10: w = g(3) * 10
            For i = mPaperCount - 1 To 0 Step -1
                If SameSize(mPapers(i).Wide, mPapers(i).Tall, w, t, 10) Then n = i
            Next
            If n < 0 And mAnySize And w >= mLow(0) And w <= mHigh(0) And t >= mLow(1) And t <= mHigh(1) Then n = -2
        End If
    End If
    If n = -2 Then
        Put2 p, DM_PAPER, 256: Put2 p, DM_TALL, g(2): Put2 p, DM_WIDE, g(3)
    Else
        If n < 0 Then n = mFirst
        If mPapers(n).Id > 32767 Then i = mPapers(n).Id - 65536 Else i = mPapers(n).Id
        Put2 p, DM_PAPER, i
        Put2 p, DM_TALL, (mPapers(n).Tall + 5) \ 10: Put2 p, DM_WIDE, (mPapers(n).Wide + 5) \ 10
    End If
    ' zoom: whatever is asked (the page is drawn smaller or larger)
    Put2 p, DM_ZOOM, IIf(g(4) >= 1, g(4), 100)
    Put2 p, DM_COPIES, IIf(g(5) >= 1 And g(5) <= mMost, g(5), mCopies)
    Put2 p, DM_BIN, IIf(Merge And BinOf(g(6)) >= 0, g(6), mBin)
    ' quality: below 0 one of four grades, above 0 dots in an inch
    n = -1
    If g(7) > 0 Then
        For i = mDpiCount - 1 To 0 Step -1
            If mDpi(0, i) = g(7) And (n < 0 Or mDpi(1, i) = g(10)) Then n = i
        Next
    End If
    If n >= 0 Then
        Put2 p, DM_QUALITY, mDpi(0, n): Put2 p, DM_DOWN, mDpi(1, n)
    Else
        If g(7) < 0 And g(7) >= -4 Then i = g(7) Else i = mDpiX
        If i < 0 Then If (mGrades And ShiftLeft(1, GradeOf(i))) = 0 Then i = mDpiX
        Put2 p, DM_QUALITY, i: Put2 p, DM_DOWN, mDpiY
    End If
    Put2 p, DM_COLOR, IIf(g(8) = 1 Or (g(8) = 2 And mColorful), g(8), mColor)
    Put2 p, DM_DUPLEX, IIf(g(9) = 1 Or (mBothSides And (g(9) = 2 Or g(9) = 3)), g(9), mSides)
    Put2 p, DM_COLLATE, IIf(Merge, g(12) And 1, 1)
End Sub

' print-quality for DMRES_DRAFT, LOW, MEDIUM, HIGH.
Private Function GradeOf(ByVal Quality As Long) As Long
    GradeOf = Choose(-Quality, 3, 3, 4, 5)
End Function

Private Function BinOf(ByVal Id As Long) As Long
    Dim i As Long
    For i = 0 To mBinCount - 1
        If mBins(i).Id = Id Then BinOf = i: Exit Function
    Next
    BinOf = -1
End Function

' One of its abilities (DC_...).
Public Function Can(ByVal What As Long) As Long
    Select Case What
    Case 2, 3, 16: Can = mPaperCount + IIf(mAnySize, 1, 0)       ' DC_PAPERS, DC_PAPERSIZE, DC_PAPERNAMES
    Case 6, 12: Can = mBinCount                                   ' DC_BINS, DC_BINNAMES
    Case 7: Can = IIf(mBothSides, 1, 0)                           ' DC_DUPLEX
    Case 13: Can = mDpiCount                                      ' DC_ENUMRESOLUTIONS
    Case 17: Can = 90                                             ' DC_ORIENTATION
    Case 18: Can = mMost                                          ' DC_COPIES
    Case 22: Can = IIf(mCollates, 1, 0)                           ' DC_COLLATE
    Case 32: Can = IIf(mColorful, 1, 0)                           ' DC_COLORDEVICE
    Case Else: Can = -1
    End Select
End Function

Public Function Has(ByVal What As Long, ByVal Value As Long) As Boolean
    If What = 2 Then Has = PaperOf(Value) >= 0 Or (Value = 256 And mAnySize)
    If What = 6 Then Has = BinOf(Value) >= 0
End Function

' ---------------------------------------------------------------- the page and the job

' The page that these settings make. F: 0, 1 dots in an inch across and down as programs see them, 2, 3 the size of what can be printed on, 4, 5 of the
' paper, 6, 7 where the first begins; in dots. W, T: the paper in hundredths of a millimeter, as it lies.
Public Sub PageOf(S() As Byte, F() As Long, ByRef W As Long, ByRef T As Long)
    Dim p As LongLong, n As Long, e(0 To 3) As Long, i As Long, x As Double, y As Double, k As Long
    p = VarPtr(S(0))
    n = PaperOf(MemInteger(p + DM_PAPER) And 65535)
    If n >= 0 Then
        W = mPapers(n).Wide: T = mPapers(n).Tall
        For i = 0 To 3: e(i) = mPapers(n).Edge(i): Next
    Else
        W = MemInteger(p + DM_WIDE) * 10: T = MemInteger(p + DM_TALL) * 10
        For i = 0 To 3: e(i) = mPapers(mFirst).Edge(i): Next
    End If
    F(0) = MemInteger(p + DM_QUALITY): F(1) = MemInteger(p + DM_DOWN)
    If F(0) < 0 Then F(0) = mDpiX: F(1) = mDpiY
    If MemInteger(p + DM_SIDE) = 2 Then
        ' lying: nobody says which way the sheet is turned, so both sides are as wide as the wider one
        i = W: W = T: T = i
        i = F(0): F(0) = F(1): F(1) = i
        k = Wider(e(0), e(2)): e(0) = Wider(e(1), e(3)): e(2) = e(0): e(1) = k: e(3) = k
    End If
    If e(0) + e(2) >= W Or e(1) + e(3) >= T Then Erase e
    x = F(0) / 2540: y = F(1) / 2540
    F(4) = Int(W * x + 0.5): F(5) = Int(T * y + 0.5)
    F(6) = Int(e(0) * x + 0.5): F(7) = Int(e(1) * y + 0.5)
    F(2) = F(4) - F(6) - Int(e(2) * x + 0.5): F(3) = F(5) - F(7) - Int(e(3) * y + 0.5)
    ' zoom: an inch of the program has so many dots
    i = MemInteger(p + DM_ZOOM)
    F(0) = F(0) * CDbl(i) / 100: F(1) = F(1) * CDbl(i) / 100
    If F(0) < 1 Then F(0) = 1
    If F(1) < 1 Then F(1) = 1
End Sub

Private Function Wider(ByVal A As Long, ByVal B As Long) As Long
    If A > B Then Wider = A Else Wider = B
End Function

' What a job with these settings says of them. (What is as the printer has it anyway is left to it.)
Public Sub Describe(B As ByteList, S() As Byte)
    Dim p As LongLong, n As Long, v As Long, k As Long, w As Long, t As Long, s1 As String
    p = VarPtr(S(0))
    BytesOne B, 2                                          ' the job's attributes
    IppNumber B, &H21, "copies", MemInteger(p + DM_COPIES)
    If MemInteger(p + DM_COPIES) > 1 And mCollates Then
        IppText B, &H44, "multiple-document-handling", IIf(MemInteger(p + DM_COLLATE) = 1, "separate-documents-collated-copies", "separate-documents-uncollated-copies")
    End If
    v = MemInteger(p + DM_DUPLEX)
    If mBothSides Then IppText B, &H44, "sides", Choose(v, "one-sided", "two-sided-long-edge", "two-sided-short-edge")
    If MemInteger(p + DM_COLOR) <> mColor Or WishText("print-color-mode") <> "" Then
        IppText B, &H44, "print-color-mode", IIf(MemInteger(p + DM_COLOR) = 1, "monochrome", "color")
    End If
    v = MemInteger(p + DM_QUALITY)
    If v < 0 Then
        IppNumber B, &H23, "print-quality", GradeOf(v)
    Else
        If mGrade >= 3 And mGrade <= 5 Then IppNumber B, &H23, "print-quality", mGrade
        If v <> mDpiX Or MemInteger(p + DM_DOWN) <> mDpiY Or WishText("printer-resolution") <> "" Then IppDots B, "printer-resolution", v, MemInteger(p + DM_DOWN)
    End If
    If mUnscaled Then IppText B, &H44, "print-scaling", "none"
    ' the paper, and the bin when it is another than the printer would take
    n = PaperOf(MemInteger(p + DM_PAPER) And 65535)
    k = BinOf(MemInteger(p + DM_BIN))
    If k >= 0 Then If mBins(k).Word = "auto" Then k = -1
    If n >= 0 Then
        w = mPapers(n).Wide: t = mPapers(n).Tall: s1 = mPapers(n).Word
    Else
        w = MemInteger(p + DM_WIDE) * 10: t = MemInteger(p + DM_TALL) * 10
        s1 = Millimeters(w) & "x" & Millimeters(t) & "mm"
        s1 = "custom_" & s1 & "_" & s1
    End If
    If k < 0 Then
        IppText B, &H44, "media", s1
    Else
        IppMark B, &H34, "media-col"
        IppMark B, &H4A, "media-size"
        IppMark B, &H34, ""
        IppMark B, &H4A, "x-dimension": IppNumber B, &H21, "", w
        IppMark B, &H4A, "y-dimension": IppNumber B, &H21, "", t
        IppMark B, &H37, ""
        IppMark B, &H4A, "media-source": IppText B, &H44, "", mBins(k).Word
        IppMark B, &H37, ""
    End If
End Sub

Private Function Millimeters(ByVal V As Long) As String
    Millimeters = V \ 100
    If V Mod 100 > 0 Then Millimeters = Millimeters & "." & Right$("0" & V Mod 100, 2)
End Function
