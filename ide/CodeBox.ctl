VERSION 5.00
Begin VB.UserControl CodeBox
   AutoRedraw      =   -1  'True
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   MousePointer    =   1  'Arrow
   ScaleHeight     =   240
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   320
   Begin VB.Timer Blink
      Enabled         =   0   'False
      Interval        =   530
      Left            =   120
      Top             =   120
   End
   Begin UBEIde.CodeMap Map
      Height          =   1800
      Left            =   2400
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   600
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Timer Pull
      Enabled         =   0   'False
      Interval        =   60
      Left            =   720
      Top             =   120
   End
End
Attribute VB_Name = "CodeBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The editor (ide/DESIGN.md "The editor"): shows and changes a TextBuffer. Lines and columns count from 0; a column is a place before a letter.
Option Explicit

Public Event CaretMoved()
Public Event Edited()
' Undo (Back) or Redo has done a step that other texts have too.
Public Event Repeated(ByVal Back As Boolean, ByVal Link As Long)     ' Link 0: over a TextBuffer.TakeAgain
' The cursor left lines that were changed: First to Last are to be tidied.
Public Event LinesDone(ByVal First As Long, ByVal Last As Long)
' A letter was typed (after it is in the text).
Public Event Typed(ByVal Letter As String)
' The first change since AsksFirst was set; Cancel leaves the text as it is.
Public Event BeforeChange(ByRef Cancel As Boolean)
' A choice was made in the list that ShowList opened.
Public Event ListTaken(ByVal Purpose As Long, ByVal Index As Long, ByVal Text As String)
' One of the two fields over the text was clicked: the list for it is wanted.
' Which: 1 the left list (objects), 2 the right one
Public Event HeadAsked(ByVal Which As Long)
Public Event MarginClicked(ByVal Index As Long)
' The mouse rests on the text.
Public Event Hovered(ByVal L As Long, ByVal C As Long)
Public Event MenuAsked()
' Every key before the box uses it; KeyCode 0 takes it away.
Public Event KeyAsked(ByRef KeyCode As Integer, ByVal Shift As Integer)
Public Event Entered()

Private Const LIST_WORDS As Long = 1       ' Purpose of a list: it completes a word at the cursor; 2 and 3: the lists of the two fields
Private Const LIST_HEAD0 As Long = 2
Private Const LIST_HEAD1 As Long = 3

Public TabSize As Long
Public AsksFirst As Boolean
Public ReadOnly As Boolean
Public ShowsHead As Boolean                ' the two fields for objects and procedures
Public ShowsNumbers As Boolean
Public ShowsMargin As Boolean
Public ShowsMap As Boolean                 ' the overview at the right (CodeMap)

Private WithEvents mBuffer As TextBuffer
Private mL As Long, mC As Long             ' the cursor
Private mAL As Long, mAC As Long           ' the other end of what is selected
Private mWish As Long                      ' the place in pixels that Up and Down keep, -1: none
Private mTop As Long                       ' the first line that is seen
Private mLeft As Long                      ' in pixels
Private mEditSteps As Long              ' the buffer's StepsDone before those changes
Private mFirstEdit As Long, mLastEdit As Long      ' the lines changed since the last LinesDone, -1: none
Private mSettling As Boolean
Private mOver As Boolean                   ' Insert: letters replace letters

Private mCw As Long, mRowHigh As Long, mGutter As Long, mMarks As Long, mHeadHigh As Long
Private mWide As Long, mHigh As Long, mRows As Long
Private mTextWide As Long                  ' the widest line seen
Private mTextEnd As Long                   ' where the text ends at the right: there the overview begins, or the bar
Private mUpright As BarPart, mFlat As BarPart
Private mCaretOn As Boolean, mHasFocus As Boolean
Private mPress As Long                     ' what the mouse does: 1 selects, 2 upright bar, 3 flat bar, 4 may drag the text, 5 drags it, 6 selects lines, 7 the bar of the list
Private mPressX As Long, mPressY As Long, mMouseX As Long, mMouseY As Long
Private mDropL As Long, mDropC As Long
Private mWordL As Long, mWordA As Long, mWordB As Long, mByWord As Boolean

Private mRunLine As Long, mCallLine As Long
Private mWrongs As Long, mWrongL() As Long, mWrongC() As Long, mWrongN() As Long, mWrongText() As String

Private mPurpose As Long                   ' of the open list, 0: none
Private mItems() As String, mKinds() As Long, mItemCount As Long, mChosen As Long, mListTop As Long
Private mListC As Long                     ' where the word begins that the list completes
Private mListX As Long, mListY As Long, mListW As Long, mListRows As Long, mListSure As Boolean
Private mListBar As BarPart
Private mTip As String, mTipX As Long, mTipY As Long, mTipBoldAt As Long, mTipBoldSize As Long, mTipUnder As Boolean
Private mTipMouse As Boolean, mTipL As Long, mTipA As Long, mTipB As Long          ' it came because the mouse rests on this word
Private mHeads(0 To 1) As String
Private mHalf As String                              ' the first half of a letter that has two
Private mMaking As String, mMakingAt As Long         ' the text of an input method, not yet in the buffer
Private mQuiet As Long                     ' above 0: nothing is drawn

Private Sub UserControl_Initialize()
    TabSize = 4
    ShowsHead = True: ShowsNumbers = True: ShowsMargin = True
    mRunLine = -1: mCallLine = -1: mFirstEdit = -1: mWish = -1
    Set mUpright = New BarPart: Set mFlat = New BarPart: Set mListBar = New BarPart
    Set mBuffer = New TextBuffer
    Set Map.Buffer = mBuffer
    UseFont "Courier New", 10
End Sub

Public Sub UseFont(ByVal Face As String, ByVal Points As Single)
    UserControl.Font.Name = Face
    UserControl.Font.Size = Points
    UserControl.Font.Bold = False
    mCw = TextWidth("0000000000") / 10
    mRowHigh = TextHeight("Ag") + Dp(2)
    Measure
End Sub

Public Property Get Buffer() As TextBuffer
    Set Buffer = mBuffer
End Property

Public Property Set Buffer(ByVal NewBuffer As TextBuffer)
    Set mBuffer = NewBuffer
    Set Map.Buffer = NewBuffer
    mL = 0: mC = 0: mAL = 0: mAC = 0: mTop = 0: mLeft = 0: mFirstEdit = -1: mTextWide = 0: mWish = -1
    mWrongs = 0: mRunLine = -1: mCallLine = -1
    mPurpose = 0: mTip = ""
    Measure
    Draw
End Property

' ---------------------------------------------------------------- places

Private Sub Measure()
    Dim digits As Long
    If mRowHigh = 0 Or mCw = 0 Then Exit Sub
    mWide = ScaleWidth: mHigh = ScaleHeight
    mHeadHigh = IIf(ShowsHead, Dp(26), 0)
    mMarks = IIf(ShowsMargin, Dp(18), 0)
    digits = Len(CStr(mBuffer.Count)): If digits < 3 Then digits = 3
    mGutter = mMarks + IIf(ShowsNumbers, digits * mCw + Dp(8), 0) + IIf(ShowsMargin, Dp(6), Dp(4))
    mRows = (mHigh - mHeadHigh - BarWide) \ mRowHigh
    If mRows < 1 Then mRows = 1
    PlaceMap
    mUpright.Length = mHigh - mHeadHigh - BarWide
    mUpright.Page = mRows
    mUpright.Total = mBuffer.Count + mRows \ 2
    If mBuffer.Count <= mRows Then mUpright.Total = mBuffer.Count
    mFlat.Length = mWide - BarWide
    mFlat.Page = mTextEnd - mGutter
    mFlat.Total = mTextWide + 4 * mCw
    mUpright.Value = mTop: mTop = mUpright.Value
    If mFlat.Total < mLeft + mFlat.Page And mLeft > 0 Then mFlat.Total = mLeft + mFlat.Page
    mFlat.Value = mLeft: mLeft = mFlat.Value
End Sub

' The overview gets a part of the width, and none where that would be too narrow.
Private Sub PlaceMap()
    Dim w As Long, h As Long
    If ShowsMap Then w = Least((mWide - mGutter - BarWide) \ 7, Dp(110))
    h = mHigh - mHeadHigh - BarWide
    If w < Dp(48) Or h < Dp(40) Then w = 0
    mTextEnd = mWide - BarWide - w
    If w > 0 Then If Map.Left <> mTextEnd Or Map.Top <> mHeadHigh Or Map.Width <> w Or Map.Height <> h Then Map.Move mTextEnd, mHeadHigh, w, h
End Sub

' It shows the same as the text now. (The list of the field above it lies over it.)
Private Sub DrawMap()
    Dim yes As Boolean
    yes = mTextEnd < mWide - BarWide And mPurpose <> LIST_HEAD1
    If yes Then Map.Follow mUpright.Total, mTop, mRows, mL, mAL, mRunLine, mCallLine, mWrongL, mWrongs
    If Map.Visible <> yes Then Map.Visible = yes
End Sub

Private Function BarWide() As Long
    BarWide = Dp(14)
End Function

' A line with tabs or with letters that are not as wide as the others.
Private Function IsOdd(ByVal Text As String) As Boolean
    Dim k As Long, c As Long
    For k = 1 To Len(Text)
        c = AscW(Mid$(Text, k, 1))
        If c < 32 Or c > 591 Then IsOdd = True: Exit Function
    Next
End Function

Private Function IsHighHalf(ByVal Letter As String) As Boolean
    IsHighHalf = (AscW(Letter) And &HFC00&) = &HD800&
End Function

Private Function IsLowHalf(ByVal Letter As String) As Boolean
    IsLowHalf = (AscW(Letter) And &HFC00&) = &HDC00&
End Function

Private Function NextX(ByVal X As Long, ByVal Text As String, ByRef K As Long) As Long
    Dim c As Long, n As Long
    c = AscW(Mid$(Text, K, 1))
    n = 1
    If c = 9 Then
        NextX = (X \ (TabSize * mCw) + 1) * TabSize * mCw
    ElseIf c >= 0 And c <= 591 Then
        NextX = X + mCw
    Else
        If K < Len(Text) Then If IsHighHalf(Mid$(Text, K, 1)) Then n = 2
        NextX = X + TextWidth(Mid$(Text, K, n))
    End If
    K = K + n
End Function

' How far from the start of the line column C is.
Private Function XOf(ByVal Text As String, ByVal C As Long) As Long
    Dim k As Long
    If Not IsOdd(Text) Then XOf = C * mCw: Exit Function
    k = 1
    Do While k <= C And k <= Len(Text)
        XOf = NextX(XOf, Text, k)
    Loop
End Function

Private Function ColumnAt(ByVal Text As String, ByVal X As Long) As Long
    Dim k As Long, k0 As Long, at As Long, further As Long
    If X < 0 Then Exit Function
    If Not IsOdd(Text) Then
        ColumnAt = (X + mCw \ 2) \ mCw
        If ColumnAt > Len(Text) Then ColumnAt = Len(Text)
        Exit Function
    End If
    k = 1
    Do While k <= Len(Text)
        k0 = k
        further = NextX(at, Text, k)
        If X < (at + further) \ 2 Then ColumnAt = k0 - 1: Exit Function
        at = further
    Loop
    ColumnAt = Len(Text)
End Function

Private Function RowY(ByVal L As Long) As Long
    RowY = mHeadHigh + (L - mTop) * mRowHigh
End Function

Private Function LineAt(ByVal Y As Long) As Long
    If Y < mHeadHigh Then LineAt = mTop - 1 Else LineAt = mTop + (Y - mHeadHigh) \ mRowHigh
    If LineAt < 0 Then LineAt = 0
    If LineAt >= mBuffer.Count Then LineAt = mBuffer.Count - 1
End Function

' ---------------------------------------------------------------- drawing

Private Sub Fill(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    If X2 > X1 And Y2 > Y1 Then Line (X1, Y1)-(X2 - 1, Y2 - 1), Color, BF
End Sub

Private Sub Write1(ByVal X As Long, ByVal Y As Long, ByVal Text As String, ByVal Color As Long)
    CurrentX = X: CurrentY = Y
    ForeColor = Color
    Print Text;
End Sub

Public Sub Draw()
    Dim r As Long
    If mQuiet > 0 Or mRowHigh = 0 Then Exit Sub
    For r = 0 To mRows
        DrawRow mTop + r
    Next
    DrawBars
    DrawHead
    DrawOver
    DrawMap
End Sub

' One line, when nothing else changed.
Private Sub DrawLine1(ByVal L As Long)
    If mQuiet > 0 Or L < mTop Or L > mTop + mRows Then Exit Sub
    DrawRow L
    DrawBars
    DrawOver
End Sub

' The line belongs to a comment that began on a line before.
Private Function IsCarried(ByVal L As Long) As Boolean
    Dim k As Long
    k = L
    Do While k > 0
        If Not GoesOn(mBuffer.Item(k - 1)) Then Exit Do
        k = k - 1
    Loop
    Do While k < L
        IsCarried = IsCarried Or EndsInComment(mBuffer.Item(k))
        k = k + 1
    Loop
End Function

Private Sub DrawRow(ByVal L As Long)
    Dim y As Long, t As String, back As Long, ink As Long, p() As Piece, n As Long, k As Long, x0 As Long, tint As Long, odd As Boolean
    Dim l1 As Long, c1 As Long, l2 As Long, c2 As Long, xa As Long, xb As Long, marks As Long, last As Long, s As String, first As Long
    y = RowY(L)
    If y >= mHigh Then Exit Sub
    Fill 0, y, mWide, y + mRowHigh, cPaper
    ' (CompareBox: 4 a line that differs, 8 a line that is not there on this side)
    If (mBuffer.Mark(L) And 12) <> 0 Then Fill mGutter - Dp(2), y, mWide, y + mRowHigh, IIf((mBuffer.Mark(L) And 4) <> 0, cTip, cFace)
    If L >= mBuffer.Count Then
        If mMarks > 0 Then Fill 0, y, mGutter - Dp(6), y + mRowHigh, cFace
        Exit Sub
    End If
    back = cPaper: ink = -1
    t = mBuffer.Item(L)
    If mMaking <> "" And L = mL Then t = Left$(t, mC) & mMaking & Mid$(t, mC + 1)
    marks = mBuffer.Mark(L)
    If (marks And 2) <> 0 Then back = cStop: ink = cStopInk
    If L = mRunLine Then
        back = cRunning: ink = -1
    ElseIf L = mCallLine Then
        back = cCalling: ink = -1
    End If
    x0 = mGutter - mLeft
    odd = IsOdd(t)
    If back <> cPaper Then
        xa = Len(t) - Len(LTrim$(t))
        Fill Most(x0 + XOf(t, xa), mGutter), y, x0 + XOf(t, Len(t)), y + mRowHigh, back
    End If
    ' what is selected
    Range l1, c1, l2, c2
    If L >= l1 And L <= l2 And (l1 <> l2 Or c1 <> c2) And Not (L = l2 And c2 = 0) Then
        If L = l1 Then xa = XOf(t, c1) Else xa = 0
        If L = l2 Then xb = XOf(t, c2) Else xb = XOf(t, Len(t)) + mCw \ 2
        Fill Most(x0 + xa, mGutter), y, x0 + xb, y + mRowHigh, cChosen
        If back = cStop Then ink = -1
    End If
    ' the text
    If t <> "" Then
        n = Pieces(t, p, IsCarried(L))
        first = mLeft \ mCw
        last = first + (mTextEnd - mGutter) \ mCw + 1
        For k = 0 To n - 1
            tint = cInk
            If p(k).Kind = PC_WORD Then tint = cWord Else If p(k).Kind = PC_COMMENT Then tint = cComment
            If ink <> -1 Then tint = ink
            If odd Then
                WriteOdd x0, y + Dp(1), t, p(k).At, p(k).Size, tint
            ElseIf p(k).At - 1 <= last And p(k).At + p(k).Size > first Then
                s = Mid$(t, p(k).At, Least(p(k).Size, last - p(k).At + 2))
                Write1 x0 + (p(k).At - 1) * mCw, y + Dp(1), s, tint
            End If
        Next
    End If
    ' the line between two procedures
    If L > 0 And ShowsMargin Then If IsProcEnd(mBuffer.Item(L - 1)) Then Line (mGutter - Dp(6), y)-(mWide, y), cEdge
    ' mistakes
    For k = 0 To mWrongs - 1
        If mWrongL(k) = L Then
            xa = x0 + XOf(t, mWrongC(k)): xb = x0 + XOf(t, mWrongC(k) + mWrongN(k))
            If xb <= xa Then xb = xa + mCw
            Wave Most(xa, mGutter), xb, y + mRowHigh - Dp(2)
        End If
    Next
    If L = mL Then
        xa = x0 + XOf(t, mC)
        If mMaking <> "" Then
            xb = x0 + XOf(t, mC + Len(mMaking))
            Line (xa, y + mRowHigh - Dp(2))-(xb, y + mRowHigh - Dp(2)), cInk
            xa = x0 + XOf(t, mC + mMakingAt)
            Fill xa, y, xa + Dp(2), y + mRowHigh, cInk
        ElseIf mCaretOn And mHasFocus And xa >= mGutter - Dp(1) Then
            If mOver And mC < Len(t) Then
                Fill xa, y + mRowHigh - Dp(3), xa + mCw, y + mRowHigh, cInk
            Else
                Fill xa, y, xa + Dp(2), y + mRowHigh, cInk
            End If
        End If
    End If
    If mPress = 5 And L = mDropL Then xa = x0 + XOf(t, mDropC): Fill xa, y, xa + Dp(2), y + mRowHigh, cSoft
    ' the margin
    If mMarks > 0 Then
        Fill 0, y, mGutter - Dp(6), y + mRowHigh, cFace
        If mLeft > 0 Then Fill mGutter - Dp(6), y, mGutter - Dp(1), y + mRowHigh, cPaper
        If ShowsNumbers Then s = CStr(L + 1): Write1 mGutter - Dp(10) - Len(s) * mCw, y + Dp(1), s, IIf(L = mL And mHasFocus, cInk, cSoft)
        xa = mMarks \ 2: xb = y + mRowHigh \ 2
        If (marks And 1) <> 0 Then Fill xa - Dp(5), xb - Dp(5), xa + Dp(6), xb + Dp(6), cNavy: Fill xa - Dp(4), xb - Dp(4), xa + Dp(5), xb + Dp(5), cChosen
        If (marks And 2) <> 0 Then Dot xa, xb, Dp(5), cStop
        If L = mRunLine Or L = mCallLine Then
            For k = 0 To Dp(5)
                Fill xa - Dp(2) + k, xb - Dp(5) + k, xa - Dp(1) + k, xb + Dp(5) - k + 1, IIf(L = mRunLine, RGB(224, 170, 0), RGB(60, 160, 80))
            Next
        End If
    ElseIf mLeft > 0 Then
        Fill 0, y, mGutter - Dp(1), y + mRowHigh, cPaper
    End If
End Sub

Private Sub Dot(ByVal X As Long, ByVal Y As Long, ByVal Radius As Long, ByVal Color As Long)
    FillStyle = 0: FillColor = Color
    Circle (X, Y), Radius, Color
    FillStyle = 1
End Sub

Private Sub WriteOdd(ByVal X0 As Long, ByVal Y As Long, ByVal Text As String, ByVal At As Long, ByVal Size As Long, ByVal Color As Long)
    Dim k As Long, k0 As Long, x As Long
    x = XOf(Text, At - 1)
    k = At
    Do While k < At + Size
        k0 = k
        If X0 + x > mWide Then Exit Do
        x = NextX(x, Text, k)
        If Mid$(Text, k0, 1) <> vbTab Then Write1 X0 + XOf(Text, k0 - 1), Y, Mid$(Text, k0, k - k0), Color
    Loop
End Sub

Private Sub Wave(ByVal X1 As Long, ByVal X2 As Long, ByVal Y As Long)
    Dim x As Long, s As Long, up As Boolean
    s = Dp(2)
    For x = X1 To X2 - 1 Step s
        If up Then Line (x, Y)-(x + s, Y - s), cWrong Else Line (x, Y - s)-(x + s, Y), cWrong
        up = Not up
    Next
End Sub

Private Function Most(ByVal A As Long, ByVal B As Long) As Long
    If A > B Then Most = A Else Most = B
End Function

Private Function Least(ByVal A As Long, ByVal B As Long) As Long
    If A < B Then Least = A Else Least = B
End Function

Private Sub DrawBars()
    Dim w As Long, x As Long, y As Long, k As Long, m As Long
    w = BarWide
    x = mWide - w: y = mHigh - w
    Fill x, mHeadHigh, mWide, mHigh, cFace
    Fill 0, y, x, mHigh, cFace
    If mUpright.Needed Then Fill x + Dp(3), mHeadHigh + mUpright.ThumbAt, mWide - Dp(3), mHeadHigh + mUpright.ThumbAt + mUpright.ThumbSize, IIf(mPress = 2, cSoft, cThumb)
    If mFlat.Needed Then Fill mFlat.ThumbAt, y + Dp(3), mFlat.ThumbAt + mFlat.ThumbSize, mHigh - Dp(3), IIf(mPress = 3, cSoft, cThumb)
    ' where the mistakes are
    For k = 0 To mWrongs - 1
        m = mHeadHigh + CLng(CDbl(mUpright.Length) * mWrongL(k) / Most(mUpright.Total, 1))
        Fill mWide - Dp(4), m, mWide, m + Dp(2), cWrong
    Next
End Sub

Private Sub DrawHead()
    Dim k As Long, x1 As Long, x2 As Long, y As Long
    If mHeadHigh = 0 Then Exit Sub
    Fill 0, 0, mWide, mHeadHigh, cFace
    For k = 0 To 1
        x1 = Dp(3) + k * (mWide \ 2): x2 = (k + 1) * (mWide \ 2) - Dp(3)
        Fill x1, Dp(3), x2, mHeadHigh - Dp(3), cEdge
        Fill x1 + 1, Dp(3) + 1, x2 - 1, mHeadHigh - Dp(3) - 1, cPaper
        Write1 x1 + Dp(6), (mHeadHigh - TextHeight("Ag")) \ 2, Fitting(mHeads(k), x2 - x1 - Dp(28)), cInk
        For y = 0 To Dp(4)
            Fill x2 - Dp(14) + y, mHeadHigh \ 2 - Dp(2) + y, x2 - Dp(14) + Dp(9) - y, mHeadHigh \ 2 - Dp(1) + y, cSoft
        Next
    Next
End Sub

Private Function Fitting(ByVal Text As String, ByVal Wide As Long) As String
    Fitting = Text
    If TextWidth(Text) <= Wide Then Exit Function
    Do While Len(Fitting) > 1 And TextWidth(Fitting) > Wide - 2 * mCw
        Fitting = Left$(Fitting, Len(Fitting) - 1)
    Loop
    Fitting = Fitting & ".."
End Function

' What lies over the text: the list and the tip.
Private Sub DrawOver()
    Dim k As Long, y As Long, i As Long, w As Long, h As Long, x As Long
    If mTip <> "" Then DrawTip
    If mPurpose = 0 Then Exit Sub
    h = mListRows * mRowHigh + 2
    Fill mListX, mListY, mListX + mListW, mListY + h, cSoft
    Fill mListX + 1, mListY + 1, mListX + mListW - 1, mListY + h - 1, cPaper
    For k = 0 To mListRows - 1
        i = mListTop + k
        If i >= mItemCount Then Exit For
        y = mListY + 1 + k * mRowHigh
        If i = mChosen Then
            If mListSure Then
                Fill mListX + 1, y, mListX + mListW - 1, y + mRowHigh, cChosen
            Else
                Line (mListX + 1, y)-(mListX + mListW - 2, y + mRowHigh - 1), cNavy, B
            End If
        End If
        x = mListX + Dp(6)
        If mPurpose = LIST_WORDS Then Badge x, y + (mRowHigh - Dp(9)) \ 2, mKinds(i): x = x + Dp(16)
        FontBold = (mPurpose = LIST_HEAD1 And mKinds(i) <> 0)
        Write1 x, y + Dp(1), Fitting(mItems(i), mListX + mListW - x - Dp(14)), cInk
        FontBold = False
    Next
    If mListBar.Needed Then
        x = mListX + mListW - Dp(10)
        Fill x, mListY + 1, mListX + mListW - 1, mListY + h - 1, cFace
        Fill x + Dp(2), mListY + 1 + mListBar.ThumbAt, mListX + mListW - Dp(3), mListY + 1 + mListBar.ThumbAt + mListBar.ThumbSize, cThumb
    End If
End Sub

Private Sub DrawTip()
    Dim rows() As String, k As Long, w As Long, h As Long, x As Long, y As Long, s As String, at As Long
    rows = Split(mTip, vbLf)
    For k = 0 To UBound(rows)
        If TextWidth(rows(k)) > w Then w = TextWidth(rows(k))
    Next
    w = w + Dp(10) + mTipBoldSize * Dp(1): h = (UBound(rows) + 1) * mRowHigh + Dp(6)
    x = mTipX: y = mTipY
    If x + w > mTextEnd Then x = Most(mTextEnd - w, 0)
    If (y + h > mHigh Or Not mTipUnder) And y - mRowHigh - h - Dp(4) >= mHeadHigh Then y = y - mRowHigh - h - Dp(4)
    Fill x, y, x + w, y + h, cEdge
    Fill x + 1, y + 1, x + w - 1, y + h - 1, cTip
    For k = 0 To UBound(rows)
        s = rows(k)
        If k = 0 And mTipBoldSize > 0 Then
            Write1 x + Dp(5), y + Dp(3), Left$(s, mTipBoldAt - 1), cTipInk
            at = CurrentX
            FontBold = True
            Write1 at, y + Dp(3), Mid$(s, mTipBoldAt, mTipBoldSize), cTipInk
            at = CurrentX
            FontBold = False
            Write1 at, y + Dp(3), Mid$(s, mTipBoldAt + mTipBoldSize), cTipInk
        Else
            Write1 x + Dp(5), y + Dp(3) + k * mRowHigh, s, cTipInk
        End If
    Next
End Sub

' What an entry of the list is: 1 a procedure, 2 a property, 3 an event, 4 a constant, 5 a class or type, 6 a variable, else a word.
Private Sub Badge(ByVal X As Long, ByVal Y As Long, ByVal Kind As Long)
    Dim s As Long
    s = Dp(9)
    Select Case Kind
    Case 1: Fill X, Y + s \ 4, X + s, Y + s, RGB(126, 87, 194)
    Case 2: Fill X, Y, X + s, Y + s, RGB(70, 130, 180): Fill X + Dp(2), Y + Dp(3), X + s - Dp(2), Y + Dp(4), vbWhite: Fill X + Dp(2), Y + Dp(6), X + s - Dp(2), Y + Dp(7), vbWhite
    Case 3: Dot X + s \ 2, Y + s \ 2, s \ 2, RGB(214, 160, 0)
    Case 4: Line (X, Y)-(X + s - 1, Y + s - 1), RGB(60, 140, 90), B: Line (X + Dp(2), Y + s \ 2)-(X + s - Dp(2), Y + s \ 2), RGB(60, 140, 90)
    Case 5: Line (X, Y)-(X + s - 1, Y + s - 1), RGB(190, 100, 30), B: Fill X, Y, X + s, Y + Dp(3), RGB(190, 100, 30)
    Case 6: Fill X + Dp(2), Y + Dp(2), X + s - Dp(1), Y + s - Dp(1), cSoft
    Case Else: Line (X, Y + s \ 2)-(X + s, Y + s \ 2), cWord
    End Select
End Sub

' ---------------------------------------------------------------- what the owner tells

Public Sub SetHeads(ByVal Left1 As String, ByVal Right1 As String)
    If mHeads(0) = Left1 And mHeads(1) = Right1 Then Exit Sub
    mHeads(0) = Left1: mHeads(1) = Right1
    If mQuiet = 0 Then DrawHead: DrawOver
End Sub

Public Property Get Heads(ByVal Which As Long) As String
    Heads = mHeads(Which)
End Property

' The statement that runs next, and the one whose call is shown; -1 for none.
Public Sub SetRunning(ByVal RunLine As Long, ByVal CallLine As Long)
    If mRunLine = RunLine And mCallLine = CallLine Then Exit Sub
    mRunLine = RunLine: mCallLine = CallLine
    Draw
End Sub

Public Sub ClearWrongs()
    mWrongs = 0
End Sub

' A mistake: Size letters from column C on are underlined. (Draw shows it.)
Public Sub AddWrong(ByVal L As Long, ByVal C As Long, ByVal Size As Long, ByVal Message As String)
    If mWrongs = 0 Then ReDim mWrongL(0 To 63): ReDim mWrongC(0 To 63): ReDim mWrongN(0 To 63): ReDim mWrongText(0 To 63)
    If mWrongs > UBound(mWrongL) Then
        ReDim Preserve mWrongL(0 To 2 * mWrongs): ReDim Preserve mWrongC(0 To 2 * mWrongs): ReDim Preserve mWrongN(0 To 2 * mWrongs): ReDim Preserve mWrongText(0 To 2 * mWrongs)
    End If
    mWrongL(mWrongs) = L: mWrongC(mWrongs) = C: mWrongN(mWrongs) = Size: mWrongText(mWrongs) = Message
    mWrongs = mWrongs + 1
End Sub

' What is wrong at a place, or "".
Public Function WrongAt(ByVal L As Long, ByVal C As Long) As String
    Dim k As Long
    For k = 0 To mWrongs - 1
        If mWrongL(k) = L And C >= mWrongC(k) - 1 And C <= mWrongC(k) + mWrongN(k) Then WrongAt = WrongAt & IIf(WrongAt = "", "", vbLf) & mWrongText(k)
    Next
End Function

' After a change of TabSize, ShowsHead and the like, or of the theme.
Public Sub Looks()
    Map.Looks TabSize
    Measure
    Draw
End Sub

Public Property Get CaretL() As Long
    CaretL = mL
End Property

Public Property Get CaretC() As Long
    CaretC = mC
End Property

Public Property Get TopLine() As Long
    TopLine = mTop
End Property

Public Property Let TopLine(ByVal L As Long)
    mTop = L
    Measure
    Draw
End Property

Public Property Get RowsSeen() As Long
    RowsSeen = mRows
End Property

Public Property Get SelText() As String
    Dim l1 As Long, c1 As Long, l2 As Long, c2 As Long
    Range l1, c1, l2, c2
    SelText = mBuffer.Part(l1, c1, l2, c2)
End Property

Public Property Let SelText(ByVal Text As String)
    Put1 Text, False
    Settle
End Property

Public Property Get HasSelection() As Boolean
    HasSelection = (mL <> mAL Or mC <> mAC)
End Property

Public Sub Range(ByRef L1 As Long, ByRef C1 As Long, ByRef L2 As Long, ByRef C2 As Long)
    If mAL < mL Or (mAL = mL And mAC <= mC) Then
        L1 = mAL: C1 = mAC: L2 = mL: C2 = mC
    Else
        L1 = mL: C1 = mC: L2 = mAL: C2 = mAC
    End If
End Sub

' Selects, with the cursor at the second place, and shows it.
Public Sub SelectRange(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long)
    CloseList
    mTip = ""
    mAL = L1: mAC = C1: mL = L2: mC = C2
    Inside mAL, mAC: Inside mL, mC
    mWish = -1
    Settle
End Sub

' The cursor goes to a line, which is shown with some lines around it.
Public Sub GoToLine(ByVal L As Long, ByVal C As Long)
    If L < mTop + 1 Or L > mTop + mRows - 3 Then mTop = Most(L - mRows \ 3, 0)
    SelectRange L, C, L, C
End Sub

' Between Hold and Release nothing is drawn.
Public Sub Hold()
    mQuiet = mQuiet + 1
End Sub

Public Sub Release()
    mQuiet = mQuiet - 1
    If mQuiet > 0 Then Exit Sub
    Inside mL, mC: Inside mAL, mAC
    Measure
    Draw
End Sub

Private Sub Inside(ByRef L As Long, ByRef C As Long)
    If L >= mBuffer.Count Then L = mBuffer.Count - 1
    If L < 0 Then L = 0
    If C > Len(mBuffer.Item(L)) Then C = Len(mBuffer.Item(L))
    If C < 0 Then C = 0
End Sub

' The name at a place, with what stands before it and a dot: a.b(1).c when it is on c.
Public Function NameAt(ByVal L As Long, ByVal C As Long, ByRef At As Long, ByRef Size As Long) As String
    Dim p() As Piece, n As Long, k As Long, t As String
    t = mBuffer.Item(L)
    n = Pieces(t, p, IsCarried(L))
    For k = 0 To n - 1
        If p(k).At - 1 <= C And p(k).At - 1 + p(k).Size > C Then Exit For
    Next
    If k = n Then Exit Function
    If p(k).Kind <> PC_NAME And LCase$(Mid$(t, p(k).At, p(k).Size)) <> "me" Then Exit Function
    At = p(k).At - 1: Size = p(k).Size
    NameAt = ChainTo(t, p, k)
End Function

' ---------------------------------------------------------------- the list and the tip

' Opens a list: Items and Kinds from 0; Chosen: what is marked first (-1: what fits the word). For Purpose 1 the word begins at column FromC.
Public Sub ShowList(ByVal Purpose As Long, ByRef Items() As String, ByRef Kinds() As Long, ByVal Count As Long, ByVal Chosen As Long, Optional ByVal FromC As Long)
    Dim k As Long, w As Long, room As Long, y As Long, x As Long
    If Count = 0 Then CloseList: Exit Sub
    mItems = Items: mKinds = Kinds
    mItemCount = Count
    mPurpose = Purpose
    mListC = FromC
    mListTop = 0
    If Purpose = LIST_WORDS Then
        For k = 0 To Count - 1
            If Len(Items(k)) > w Then w = Len(Items(k))
        Next
        x = IIf(mTextEnd < mWide - BarWide, mTextEnd, mWide)
        mListW = Least(w * mCw + Dp(44), x - Dp(20))
        mListX = Least(mGutter - mLeft + XOf(mBuffer.Item(mL), FromC) - Dp(22), x - mListW)
        If mListX < 0 Then mListX = 0
        y = RowY(mL) + mRowHigh + 1
        mListRows = Least(Count, 10)
        room = (mHigh - y - 2) \ mRowHigh
        If room < mListRows And (y - mRowHigh - mHeadHigh) \ mRowHigh > room Then
            mListRows = Least(mListRows, (y - mRowHigh - mHeadHigh) \ mRowHigh)
            y = y - mRowHigh - mListRows * mRowHigh - 4
        Else
            mListRows = Most(Least(mListRows, room), 1)
        End If
    Else
        k = Purpose - LIST_HEAD0
        mListX = Dp(3) + k * (mWide \ 2)
        mListW = mWide \ 2 - Dp(6)
        y = mHeadHigh - Dp(3)
        mListRows = Most(Least(Least(Count, 20), (mHigh - y - 4) \ mRowHigh), 1)
    End If
    mListY = y
    mListBar.Total = Count: mListBar.Page = mListRows: mListBar.Length = mListRows * mRowHigh
    mChosen = Chosen
    mListSure = (Chosen >= 0)
    If Chosen < 0 Then Match
    ShowChosen
    If Purpose <> LIST_WORDS Then mTip = ""
    Draw
End Sub

Public Property Get ListOpen() As Boolean
    ListOpen = (mPurpose <> 0)
End Property

Public Sub CloseList()
    If mPurpose = 0 Then Exit Sub
    mPurpose = 0
    If mPress = 7 Then mPress = 0
    Draw
End Sub

' The word that is written so far and that the list completes.
Private Function Begun() As String
    If mC >= mListC Then Begun = Mid$(mBuffer.Item(mL), mListC + 1, mC - mListC)
End Function

' Marks the first entry that begins with the word (the list is in the order of the alphabet).
Private Sub Match()
    Dim k As Long, w As String
    w = LCase$(Begun())
    mListSure = False
    If mChosen < 0 Then mChosen = 0
    If w = "" Then Exit Sub
    For k = 0 To mItemCount - 1
        If LCase$(Left$(mItems(k), Len(w))) = w Then mChosen = k: mListSure = True: Exit Sub
    Next
    For k = 0 To mItemCount - 1
        If LCase$(mItems(k)) > w Then Exit For
    Next
    mChosen = Least(k, mItemCount - 1)
End Sub

Private Sub ShowChosen()
    If mChosen < mListTop Then mListTop = mChosen
    If mChosen >= mListTop + mListRows Then mListTop = mChosen - mListRows + 1
    mListBar.Value = mListTop
    mListTop = mListBar.Value
End Sub

' Moves the mark; the first press only makes it sure.
Private Sub StepList(ByVal By As Long)
    If mListSure Then mChosen = Most(Least(mChosen + By, mItemCount - 1), 0)
    mListSure = True
    ShowChosen
    Draw
End Sub

' Takes the marked entry.
Private Sub TakeChosen()
    Dim p As Long, k As Long, t As String
    p = mPurpose: k = mChosen
    t = mItems(k)
    CloseList
    If p = LIST_WORDS Then
        mAL = mL: mAC = mListC
        Put1 t, True
    End If
    RaiseEvent ListTaken(p, k, t)
End Sub

' A tip at line L from column C on (Under: below the line, else above). BoldSize letters of its first line, from BoldAt on, are bold.
Public Sub ShowTip(ByVal Text As String, ByVal L As Long, ByVal C As Long, Optional ByVal Under As Boolean, Optional ByVal BoldAt As Long, Optional ByVal BoldSize As Long, Optional ByVal ByMouse As Boolean)
    Dim x As Long, y As Long
    If Text = "" Then HideTip: Exit Sub
    x = mGutter - mLeft + XOf(mBuffer.Item(L), C)
    y = RowY(L) + mRowHigh + Dp(2)
    If Text = mTip And mTipX = x And mTipY = y And mTipBoldAt = BoldAt And mTipBoldSize = BoldSize Then mTipMouse = ByMouse: Exit Sub
    mTip = Text: mTipX = x: mTipY = y
    mTipBoldAt = BoldAt: mTipBoldSize = BoldSize: mTipUnder = Under: mTipMouse = ByMouse
    If ByMouse Then mTipL = L: mTipA = C: mTipB = C + 1
    Draw
End Sub

' Takes the tip that came because the mouse rested on a word away again when the mouse is not on that word any more.
Private Sub LeaveTip(ByVal X As Single, ByVal Y As Single)
    Dim t As String
    If mTip = "" Or Not mTipMouse Then Exit Sub
    If Y >= mHeadHigh And mTop + (Y - mHeadHigh) \ mRowHigh = mTipL And mTipL < mBuffer.Count Then
        t = mBuffer.Item(mTipL)
        If X - mGutter + mLeft >= XOf(t, mTipA) And X - mGutter + mLeft <= XOf(t, mTipB) Then Exit Sub
    End If
    HideTip
End Sub

Public Sub HideTip()
    If mTip = "" Then Exit Sub
    mTip = ""
    Draw
End Sub

Public Property Get TipText() As String
    TipText = mTip
End Property

' ---------------------------------------------------------------- the buffer changed

Private Sub mBuffer_Changed(ByVal First As Long, ByVal Removed As Long, ByVal Added As Long)
    Dim k As Long, shift As Long
    shift = Added - Removed
    If shift <> 0 Then
        For k = 0 To mWrongs - 1
            If mWrongL(k) >= First + Removed Then mWrongL(k) = mWrongL(k) + shift
        Next
        If mRunLine >= First + Removed Then mRunLine = mRunLine + shift
        If mCallLine >= First + Removed Then mCallLine = mCallLine + shift
        If mFirstEdit >= 0 And mLastEdit >= First + Removed Then
            mLastEdit = mLastEdit + shift
            If mFirstEdit >= First + Removed Then mFirstEdit = mFirstEdit + shift
        End If
        If Not mHasFocus Then
            ' (another view of the same text)
            If mL >= First + Removed Then mL = mL + shift
            If mAL >= First + Removed Then mAL = mAL + shift
            If mTop >= First + Removed Then mTop = mTop + shift
        End If
    End If
    If mSettling Then Exit Sub
    If Not mHasFocus Then
        mFirstEdit = -1
        Inside mL, mC: Inside mAL, mAC
        Measure
        Draw
    ElseIf mFirstEdit < 0 Then
        mFirstEdit = First: mLastEdit = First + Added - 1
        mEditSteps = mBuffer.StepsDone - 1
    Else
        mFirstEdit = Least(mFirstEdit, First): mLastEdit = Most(mLastEdit, First + Added - 1)
    End If
End Sub

Private Sub mBuffer_MarksChanged()
    Draw
End Sub

' ---------------------------------------------------------------- changes

Private Function MayChange() As Boolean
    Dim no As Boolean
    If ReadOnly Then Beep: Exit Function
    If AsksFirst Then
        RaiseEvent BeforeChange(no)
        If no Then Exit Function
        AsksFirst = False
    End If
    MayChange = True
End Function

' Puts Text in place of what is selected; the cursor stands behind it.
Private Sub Put1(ByVal Text As String, ByVal Typing As Boolean)
    Dim l1 As Long, c1 As Long, l2 As Long, c2 As Long
    If Not MayChange() Then mAL = mL: mAC = mC: Exit Sub
    Range l1, c1, l2, c2
    mBuffer.Change l1, c1, l2, c2, Text, mL, mC, Typing
    mAL = mL: mAC = mC
    mWish = -1
    RaiseEvent Edited
End Sub

' After every command: a line that was left is told, the cursor is seen, all is drawn.
Private Sub Settle()
    Dim a As Long, b As Long
    If mFirstEdit >= 0 And Not mSettling And (mL <> mFirstEdit Or mLastEdit > mFirstEdit) Then
        a = mFirstEdit: b = Least(mLastEdit, mBuffer.Count - 1)
        mSettling = True
        mFirstEdit = -1
        mBuffer.StopTyping
        If mL >= a And mL <= b Then
            ' the line with the cursor waits until it is left
            If mL > a Then RaiseEvent LinesDone(a, mL - 1)
            If mL < b Then RaiseEvent LinesDone(mL + 1, b)
            mFirstEdit = mL: mLastEdit = mL
            mEditSteps = mBuffer.StepsDone
        Else
            RaiseEvent LinesDone(a, b)
        End If
        mSettling = False
        Inside mL, mC: Inside mAL, mAC
    End If
    CaretInView
    mCaretOn = True
    If mHasFocus Then Blink.Enabled = False: Blink.Enabled = True
    Measure
    Draw
    RaiseEvent CaretMoved
End Sub

' In LinesDone: takes back what was changed in those lines.
Public Sub TakeBack()
    Dim l As Long, c As Long
    If mBuffer.StepsDone <= mEditSteps Then Exit Sub
    mBuffer.UndoTo mEditSteps, l, c
    mL = l: mC = c: mAL = l: mAC = c
    Inside mL, mC: Inside mAL, mAC
End Sub

' The text was taken from the disk again: nothing in it was typed here.
Public Sub TextTaken(ByVal L As Long, ByVal C As Long, ByVal Top As Long)
    mFirstEdit = -1
    Inside mL, mC: Inside mAL, mAC
    GoToLine L, C
    TopLine = Top
    Measure
    Draw
End Sub

' The line with the cursor is as good as left (before saving, starting and the like).
Public Sub Leave()
    Dim a As Long, b As Long
    If mFirstEdit < 0 Then Exit Sub
    a = mFirstEdit: b = Least(mLastEdit, mBuffer.Count - 1)
    mFirstEdit = -1
    mSettling = True
    mBuffer.StopTyping
    RaiseEvent LinesDone(a, b)
    mSettling = False
    Inside mL, mC: Inside mAL, mAC
    Draw
End Sub

Private Sub CaretInView()
    Dim x As Long, room As Long, t As String
    If mL < mTop Then mTop = mL
    If mL >= mTop + mRows Then mTop = mL - mRows + 1
    t = mBuffer.Item(mL)
    x = XOf(t, Len(t)): If x > mTextWide Then mTextWide = x
    x = XOf(t, mC)
    room = mTextEnd - mGutter - mCw
    If x < mLeft Then mLeft = Most(x - 4 * mCw, 0)
    If x > mLeft + room And room > 0 Then mLeft = x - room + 4 * mCw
End Sub

Private Function Indent(ByVal L As Long) As String
    Dim t As String
    t = mBuffer.Item(L)
    Indent = Left$(t, Len(t) - Len(LTrim$(Replace(t, vbTab, " "))))
End Function

Private Sub NewLine()
    Dim s As String, l1 As Long, c1 As Long, l2 As Long, c2 As Long
    Range l1, c1, l2, c2
    s = Indent(l1)
    If c1 < Len(s) Then s = Left$(s, c1)
    mBuffer.BeginGroup
    Put1 vbCrLf & s, False
    Settle
    mBuffer.EndGroup
End Sub

Private Sub EraseBack(ByVal ByWord As Boolean)
    Dim s As String, n As Long
    If HasSelection Then Put1 "", False: Exit Sub
    If mC = 0 Then
        If mL = 0 Then Exit Sub
        mAL = mL - 1: mAC = Len(mBuffer.Item(mL - 1))
    ElseIf ByWord Then
        mAL = mL: mAC = WordLeft(mL, mC)
    Else
        s = Left$(mBuffer.Item(mL), mC)
        n = 1
        If Trim$(s) = "" Then n = (mC - 1) Mod TabSize + 1      ' in the indentation: one step of it
        If n = 1 And mC > 1 Then If IsLowHalf(Mid$(s, mC, 1)) Then n = 2
        mAL = mL: mAC = mC - n
    End If
    Put1 "", False
End Sub

Private Sub EraseNext(ByVal ByWord As Boolean)
    Dim c As Long, t As String
    If HasSelection Then Put1 "", False: Exit Sub
    t = mBuffer.Item(mL)
    If mC = Len(t) Then
        If mL = mBuffer.Count - 1 Then Exit Sub
        mAL = mL + 1: mAC = 0
    Else
        c = mC + 1
        If ByWord Then
            c = WordRight(mL, mC)
        ElseIf IsHighHalf(Mid$(t, c, 1)) Then
            c = c + 1
        End If
        mAL = mL: mAC = c
    End If
    Put1 "", False
End Sub

' Moves the lines that are selected one step in or out.
Public Sub ShiftLines(ByVal Outwards As Boolean)
    Dim l1 As Long, c1 As Long, l2 As Long, c2 As Long, k As Long, n As Long, t As String
    If Not MayChange() Then Exit Sub
    Range l1, c1, l2, c2
    If c2 = 0 And l2 > l1 Then l2 = l2 - 1
    mBuffer.BeginGroup
    For k = l1 To l2
        t = mBuffer.Item(k)
        If Outwards Then
            n = 0
            Do While n < TabSize And Mid$(t, n + 1, 1) = " "
                n = n + 1
            Loop
            If n = 0 And Left$(t, 1) = vbTab Then n = 1
            If n > 0 Then mBuffer.Change k, 0, k, n, ""
        ElseIf t <> "" Then
            mBuffer.Change k, 0, k, 0, Space$(TabSize)
        End If
    Next
    mBuffer.EndGroup
    RaiseEvent Edited
    SelectLines l1, l2, HasSelection
End Sub

' Puts ' before the selected lines, or takes it away.
Public Sub CommentLines(ByVal Away As Boolean)
    Dim l1 As Long, c1 As Long, l2 As Long, c2 As Long, k As Long, t As String, p As Long
    If Not MayChange() Then Exit Sub
    Range l1, c1, l2, c2
    If c2 = 0 And l2 > l1 Then l2 = l2 - 1
    mBuffer.BeginGroup
    For k = l1 To l2
        t = mBuffer.Item(k)
        If Not Away Then
            mBuffer.Change k, 0, k, 0, "'"
        ElseIf Left$(LTrim$(t), 1) = "'" Then
            p = InStr(t, "'")
            mBuffer.Change k, p - 1, k, p, ""
        End If
    Next
    mBuffer.EndGroup
    RaiseEvent Edited
    SelectLines l1, l2, True
End Sub

Private Sub SelectLines(ByVal L1 As Long, ByVal L2 As Long, ByVal All As Boolean)
    If All Then
        mAL = L1: mAC = 0
        If L2 + 1 < mBuffer.Count Then mL = L2 + 1: mC = 0 Else mL = L2: mC = Len(mBuffer.Item(L2))
    Else
        Inside mL, mC: mAL = mL: mAC = mC
    End If
    Settle
End Sub

Public Sub Cut()
    If Not HasSelection Then Exit Sub
    If Not MayChange() Then Exit Sub
    Copy
    Put1 "", False
    Settle
End Sub

Public Sub Copy()
    Dim l1 As Long, c1 As Long, l2 As Long, c2 As Long
    If Not HasSelection Then Exit Sub
    Clipboard.Clear
    Clipboard.SetText SelText
    Range l1, c1, l2, c2
    CutShown = SelText: CutWhole = mBuffer.FullPart(l1, c1, l2, c2)
End Sub

Public Sub Paste()
    Dim t As String
    If Not Clipboard.GetFormat(vbCFText) Then Exit Sub
    t = Clipboard.GetText()
    If t = "" Then Exit Sub
    ' (the clipboard has what is seen; what is hidden with it comes along)
    If t = CutShown Then t = CutWhole
    mBuffer.StopTyping
    mBuffer.BeginGroup
    Put1 t, False
    Settle
    mBuffer.EndGroup
End Sub

' Ctrl+Y: the line with the cursor goes to the clipboard.
Public Sub CutLine()
    If Not MayChange() Then Exit Sub
    mAL = mL: mAC = 0
    If mL < mBuffer.Count - 1 Then mL = mL + 1: mC = 0 Else mC = Len(mBuffer.Item(mL))
    Cut
End Sub

Public Sub SelectAll()
    mAL = 0: mAC = 0
    mL = mBuffer.Count - 1: mC = Len(mBuffer.Item(mL))
    Draw
    RaiseEvent CaretMoved
End Sub

Public Sub DeleteSelection()
    EraseNext False
    Settle
End Sub

Public Sub UndoLast()
    If Not mBuffer.CanUndo Then Exit Sub
    If Not MayChange() Then Exit Sub
    Repeat True
End Sub

Public Sub RedoNext()
    If Not mBuffer.CanRedo Then Exit Sub
    If Not MayChange() Then Exit Sub
    Repeat False
End Sub

Private Sub Repeat(ByVal Back As Boolean)
    Dim ok As Boolean, link As Long
    CloseList
    mSettling = True
    link = mBuffer.NextLink(Back)
    If Back Then ok = mBuffer.Undo(mL, mC) Else ok = mBuffer.Redo(mL, mC)
    mSettling = False
    mAL = mL: mAC = mC
    mFirstEdit = -1
    mWish = -1
    If ok Then If link <> 0 Or mBuffer.WasWhole Then RaiseEvent Repeated(Back, link)
    RaiseEvent Edited
    Settle
End Sub

' ---------------------------------------------------------------- moving

Private Function KindOf(ByVal Letter As String) As Long
    If Letter = " " Or Letter = vbTab Or Letter = "" Then Exit Function
    If IsNameChar(AscW(Letter)) Then KindOf = 1 Else KindOf = 2
End Function

Private Function WordLeft(ByVal L As Long, ByVal C As Long) As Long
    Dim t As String, k As Long
    t = mBuffer.Item(L)
    Do While C > 0
        If KindOf(Mid$(t, C, 1)) <> 0 Then Exit Do
        C = C - 1
    Loop
    If C > 0 Then k = KindOf(Mid$(t, C, 1))
    Do While C > 0
        If KindOf(Mid$(t, C, 1)) <> k Then Exit Do
        C = C - 1
    Loop
    WordLeft = C
End Function

Private Function WordEnd(ByVal L As Long, ByVal C As Long) As Long
    Dim t As String, k As Long
    t = mBuffer.Item(L)
    If C < Len(t) Then k = KindOf(Mid$(t, C + 1, 1))
    Do While C < Len(t)
        If KindOf(Mid$(t, C + 1, 1)) <> k Then Exit Do
        C = C + 1
    Loop
    WordEnd = C
End Function

Private Function WordRight(ByVal L As Long, ByVal C As Long) As Long
    Dim t As String
    t = mBuffer.Item(L)
    If C < Len(t) Then If KindOf(Mid$(t, C + 1, 1)) <> 0 Then C = WordEnd(L, C)
    Do While C < Len(t)
        If KindOf(Mid$(t, C + 1, 1)) <> 0 Then Exit Do
        C = C + 1
    Loop
    WordRight = C
End Function

Private Sub MoveTo(ByVal L As Long, ByVal C As Long, ByVal Extend As Boolean)
    Inside L, C
    mL = L: mC = C
    If Not Extend Then mAL = L: mAC = C
    mBuffer.StopTyping
    mTip = ""
    mWish = -1
    Settle
End Sub

Private Sub MoveRows(ByVal By As Long, ByVal Extend As Boolean)
    Dim l2 As Long, wish As Long
    If mWish < 0 Then wish = XOf(mBuffer.Item(mL), mC) Else wish = mWish
    l2 = mL + By
    If l2 < 0 Then l2 = 0
    If l2 >= mBuffer.Count Then l2 = mBuffer.Count - 1
    MoveTo l2, ColumnAt(mBuffer.Item(l2), wish), Extend
    mWish = wish
End Sub

' Ctrl+Up and Ctrl+Down: the procedure before or after.
Private Sub MoveProcs(ByVal Down As Boolean, ByVal Extend As Boolean)
    Dim k As Long
    k = mL
    Do
        k = k + IIf(Down, 1, -1)
        If k < 0 Or k >= mBuffer.Count Then Exit Do
        If ProcStart(mBuffer.Item(k)) <> "" Then Exit Do
    Loop
    If k < 0 Then k = 0
    If k >= mBuffer.Count Then k = mBuffer.Count - 1
    If k < mTop Or k > mTop + mRows - 4 Then mTop = Most(k - 1, 0)
    MoveTo k, 0, Extend
End Sub

Private Function KeyInList(ByVal KeyCode As Integer) As Boolean
    KeyInList = True
    Select Case KeyCode
    Case vbKeyUp: StepList -1
    Case vbKeyDown: StepList 1
    Case vbKeyPageUp: StepList -mListRows
    Case vbKeyPageDown: StepList mListRows
    Case vbKeyEscape: CloseList
    Case vbKeyTab: TakeChosen: Settle
    Case vbKeyReturn
        If mPurpose <> LIST_WORDS Then TakeChosen: Exit Function
        If mListSure Then TakeChosen Else CloseList
        KeyInList = False
    Case vbKeyLeft, vbKeyRight, vbKeyHome, vbKeyEnd: CloseList: KeyInList = False
    Case Else: KeyInList = False
    End Select
End Function

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim ctrl As Boolean, ext As Boolean, t As String, c As Long, l1 As Long, c1 As Long, l2 As Long, c2 As Long
    On Error GoTo Fault
    RaiseEvent KeyAsked(KeyCode, Shift)
    If KeyCode = 0 Then Exit Sub
    ctrl = (Shift And 2) <> 0: ext = (Shift And 1) <> 0
    If (Shift And 4) <> 0 Then
        If KeyCode = vbKeyBack Then UndoLast: KeyCode = 0
        Exit Sub
    End If
    If ctrl Then
        ' (VB6's: Ctrl+Y cuts the line; Redo has no key there)
        Select Case KeyCode
        Case vbKeyZ: If ext Then RedoNext Else UndoLast
            Exit Sub
        Case vbKeyY: CutLine: Exit Sub
        Case vbKeyX: Cut: Exit Sub
        Case vbKeyC: Copy: Exit Sub
        Case vbKeyV: Paste: Exit Sub
        Case vbKeyA: SelectAll: Exit Sub
        End Select
    End If
    If mPurpose <> 0 Then If KeyInList(KeyCode) Then KeyCode = 0: Exit Sub
    t = mBuffer.Item(mL)
    Select Case KeyCode
    Case vbKeyLeft
        If HasSelection And Not ext And Not ctrl Then
            Range l1, c1, l2, c2
            MoveTo l1, c1, False
        ElseIf mC = 0 Then
            If mL > 0 Then MoveTo mL - 1, Len(mBuffer.Item(mL - 1)), ext
        ElseIf ctrl Then
            MoveTo mL, WordLeft(mL, mC), ext
        Else
            c = mC - 1
            If c > 0 Then If IsLowHalf(Mid$(t, c + 1, 1)) Then c = c - 1
            MoveTo mL, c, ext
        End If
    Case vbKeyRight
        If HasSelection And Not ext And Not ctrl Then
            Range l1, c1, l2, c2
            MoveTo l2, c2, False
        ElseIf mC = Len(t) Then
            If mL < mBuffer.Count - 1 Then MoveTo mL + 1, 0, ext
        ElseIf ctrl Then
            MoveTo mL, WordRight(mL, mC), ext
        Else
            c = mC + 1
            If c < Len(t) Then If IsHighHalf(Mid$(t, c, 1)) Then c = c + 1
            MoveTo mL, c, ext
        End If
    Case vbKeyUp: If ctrl Then MoveProcs False, ext Else MoveRows -1, ext
    Case vbKeyDown: If ctrl Then MoveProcs True, ext Else MoveRows 1, ext
    Case vbKeyPageUp
        If ctrl Then MoveTo mTop, 0, ext Else mTop = Most(mTop - mRows, 0): MoveRows -mRows, ext
    Case vbKeyPageDown
        If ctrl Then MoveTo mTop + mRows - 1, 0, ext Else mTop = mTop + mRows: Measure: MoveRows mRows, ext
    Case vbKeyHome
        c = Len(Indent(mL))
        If ctrl Then
            MoveTo 0, 0, ext
        ElseIf mC = c Then
            MoveTo mL, 0, ext
        Else
            MoveTo mL, c, ext
        End If
    Case vbKeyEnd
        If ctrl Then MoveTo mBuffer.Count - 1, Len(mBuffer.Item(mBuffer.Count - 1)), ext Else MoveTo mL, Len(t), ext
    Case vbKeyBack
        EraseBack ctrl
        If mPurpose = LIST_WORDS Then If mC < mListC Then mPurpose = 0 Else Match: ShowChosen
        Settle
        RaiseEvent Typed(vbBack)
    Case vbKeyDelete
        If ext And Not ctrl Then
            Cut
        Else
            EraseNext ctrl
            Settle
        End If
    Case vbKeyInsert
        If ctrl Then
            Copy
        ElseIf ext Then
            Paste
        Else
            mOver = Not mOver
            RaiseEvent CaretMoved
            DrawLine1 mL
        End If
    Case vbKeyReturn
        NewLine
        RaiseEvent Typed(vbCr)
    Case vbKeyTab
        If ctrl Then Exit Sub
        If ext Or mAL <> mL Then
            ShiftLines ext
        Else
            Put1 Space$(TabSize - (Least(mC, mAC) Mod TabSize)), True
            Settle
        End If
    Case vbKeyEscape
        HideTip
    End Select
    Exit Sub
Fault:
    Oops "UserControl_KeyDown"
End Sub

Public Property Get Overwrites() As Boolean
    Overwrites = mOver
End Property

Private Sub UserControl_KeyPress(KeyAscii As Integer)
    On Error GoTo Fault
    If (KeyAscii >= 0 And KeyAscii < 32) Or KeyAscii = 127 Then Exit Sub
    TypeLetter ChrW$(KeyAscii)
    Exit Sub
Fault:
    Oops "UserControl_KeyPress"
End Sub

' WM_CHAR with a letter that KeyAscii cannot hold (Korean, some Chinese) or half of one (an emoji): KeyPress would tell "?".
Private Sub UserControl_WindowMessage(Msg As Long, W As LongPtr, L As LongPtr, Result As LongPtr, Handled As Boolean)
    If Msg <> 258 Then Exit Sub
    If W < 32768 Or W > 65535 Then Exit Sub
    On Error GoTo Fault
    Handled = True
    If W >= 55296 And W < 56320 Then mHalf = ChrW$(CLng(W)): Exit Sub
    If W < 56320 Or W > 57343 Then mHalf = ""
    TypeLetter mHalf & ChrW$(CLng(W))
    mHalf = ""
    Exit Sub
Fault:
    Oops "UserControl_WindowMessage"
End Sub

Private Sub TypeLetter(ByVal Text As String)
    If mPurpose = LIST_WORDS And Not IsNameChar(AscW(Text)) Then
        ' a sign takes what the list marks
        If mListSure Then TakeChosen Else CloseList
    ElseIf mPurpose > LIST_WORDS Then
        FindByLetter Text
        Exit Sub
    End If
    If mOver And Not HasSelection And mC < Len(mBuffer.Item(mL)) Then mAL = mL: mAC = mC + 1
    Put1 Text, True
    If mPurpose = LIST_WORDS Then Match: ShowChosen
    Settle
    RaiseEvent Typed(Text)
End Sub

' In the lists over the text a letter goes to the next entry that begins with it.
Private Sub FindByLetter(ByVal Text As String)
    Dim k As Long, i As Long
    For k = 1 To mItemCount
        i = (mChosen + k) Mod mItemCount
        If LCase$(Left$(mItems(i), 1)) = LCase$(Text) Then mChosen = i: mListSure = True: ShowChosen: Draw: Exit Sub
    Next
End Sub

' ---------------------------------------------------------------- input methods

Private Sub PenToCaret()
    CurrentX = mGutter - mLeft + XOf(mBuffer.Item(mL), mC)       ' (where the window of the input method goes)
    CurrentY = RowY(mL)
End Sub

Private Sub UserControl_CompositionBegin(Handled As Boolean)
    On Error GoTo Fault
    Handled = True
    If HasSelection And Not ReadOnly And Not AsksFirst Then Put1 "", True: Settle       ' (as in a text box)
    PenToCaret
    Exit Sub
Fault:
    Oops "UserControl_CompositionBegin"
End Sub

Private Sub UserControl_CompositionChange(Text As String, Cursor As Long)
    On Error GoTo Fault
    If ReadOnly Then Exit Sub
    mMaking = Text: mMakingAt = Cursor
    DrawLine1 mL
    PenToCaret
    Exit Sub
Fault:
    Oops "UserControl_CompositionChange"
End Sub

Private Sub UserControl_CompositionEnd(Text As String)
    On Error GoTo Fault
    mMaking = ""                     ' (what came of it comes as keys)
    DrawLine1 mL
    Exit Sub
Fault:
    Oops "UserControl_CompositionEnd"
End Sub

' ---------------------------------------------------------------- focus

Private Sub UserControl_GotFocus()
    On Error GoTo Fault
    mHasFocus = True: mCaretOn = True
    Blink.Enabled = True
    Draw
    RaiseEvent Entered
    Exit Sub
Fault:
    Oops "UserControl_GotFocus"
End Sub

Private Sub UserControl_LostFocus()
    On Error GoTo Fault
    mHasFocus = False
    Blink.Enabled = False
    mPurpose = 0
    mTip = ""
    mMaking = ""
    Draw
    Exit Sub
Fault:
    Oops "UserControl_LostFocus"
End Sub

Private Sub Blink_Timer()
    On Error GoTo Fault
    mCaretOn = Not mCaretOn
    DrawLine1 mL
    Exit Sub
Fault:
    Oops "Blink_Timer"
End Sub

' ---------------------------------------------------------------- the mouse

Private Function OverList(ByVal X As Long, ByVal Y As Long) As Boolean
    If mPurpose <> 0 Then OverList = X >= mListX And X < mListX + mListW And Y >= mListY And Y < mListY + mListRows * mRowHigh + 2
End Function

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim l1 As Long, c1 As Long, k As Long, a As Long, b As Long, c As Long, d As Long
    On Error GoTo Fault
    mPressX = X: mPressY = Y
    If Not mHasFocus Then UserControl.SetFocus
    If OverList(X, Y) Then
        If mListBar.Needed And X >= mListX + mListW - Dp(10) Then
            mListBar.Press Y - mListY - 1
            mListTop = mListBar.Value
            mPress = 7
            Draw
        Else
            k = mListTop + (Y - mListY - 1) \ mRowHigh
            If k < mItemCount Then mChosen = k: mListSure = True: TakeChosen: Settle
        End If
        Exit Sub
    End If
    k = mPurpose
    CloseList
    HideTip
    If Y < mHeadHigh Then
        c = IIf(X < mWide \ 2, 0, 1)
        If Button = 1 And k <> LIST_HEAD0 + c Then RaiseEvent HeadAsked(c + 1)
        Exit Sub
    End If
    If X >= mWide - BarWide Then
        If Y < mHeadHigh + mUpright.Length Then mPress = 2: mUpright.Press Y - mHeadHigh: mTop = mUpright.Value: Draw
        Exit Sub
    End If
    If Y >= mHigh - BarWide Then mPress = 3: mFlat.Press X: mLeft = mFlat.Value: Draw: Exit Sub
    l1 = LineAt(Y)
    c1 = ColumnAt(mBuffer.Item(l1), X - mGutter + mLeft)
    mWish = -1: mByWord = False
    Range a, b, c, d
    If Button = 2 Then
        If Not HasSelection Or l1 < a Or l1 > c Or (l1 = a And c1 < b) Or (l1 = c And c1 > d) Then MoveTo l1, c1, False
        Exit Sub
    End If
    If Button <> 1 Then Exit Sub
    If X < mMarks Then RaiseEvent MarginClicked(l1): Exit Sub
    If X < mGutter - Dp(6) Then
        mPress = 6
        SelectLines l1, l1, True
        Exit Sub
    End If
    If HasSelection And (Shift And 1) = 0 And Not ReadOnly Then
        If (l1 > a Or (l1 = a And c1 >= b)) And (l1 < c Or (l1 = c And c1 <= d)) Then mPress = 4: Exit Sub
    End If
    mPress = 1
    MoveTo l1, c1, (Shift And 1) <> 0
    Exit Sub
Fault:
    Oops "UserControl_MouseDown"
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim want As Long
    On Error GoTo Fault
    mMouseX = X: mMouseY = Y
    If mPress = 0 Then
        want = vbIbeam
        If Y < mHeadHigh Or X >= mWide - BarWide Or Y >= mHigh - BarWide Or X < mGutter - Dp(6) Then want = vbArrow
        If OverList(X, Y) Then want = vbArrow
        If MousePointer <> want Then MousePointer = want
        LeaveTip X, Y
        Exit Sub
    End If
    Pulled
    Pull.Enabled = (mPress = 1 Or mPress = 5 Or mPress = 6) And (Y < mHeadHigh Or Y > mHigh - BarWide Or X > mTextEnd Or X < mGutter)
    Exit Sub
Fault:
    Oops "UserControl_MouseMove"
End Sub

' The mouse moves with a button down, or stays outside so that the text rolls on.
Private Sub Pulled()
    Dim l1 As Long, c1 As Long
    Select Case mPress
    Case 2: mUpright.Drag mMouseY - mHeadHigh: mTop = mUpright.Value: Draw: Exit Sub
    Case 3: mFlat.Drag mMouseX: mLeft = mFlat.Value: Draw: Exit Sub
    Case 7: mListBar.Drag mMouseY - mListY - 1: mListTop = mListBar.Value: Draw: Exit Sub
    Case 4: If Abs(mMouseX - mPressX) + Abs(mMouseY - mPressY) <= Dp(5) Then Exit Sub
        mPress = 5: MousePointer = vbArrow
    End Select
    l1 = LineAt(mMouseY)
    If mMouseY > mHigh - BarWide Then l1 = Least(mTop + mRows, mBuffer.Count - 1)
    c1 = ColumnAt(mBuffer.Item(l1), mMouseX - mGutter + mLeft)
    If mPress = 5 Then
        mDropL = l1: mDropC = c1
        If l1 < mTop Then mTop = l1 Else If l1 >= mTop + mRows Then mTop = l1 - mRows + 1
        Draw
        Exit Sub
    End If
    If mPress = 6 Then
        If l1 < mAL Then
            c1 = 0
        ElseIf l1 + 1 < mBuffer.Count Then
            l1 = l1 + 1: c1 = 0
        Else
            c1 = Len(mBuffer.Item(l1))
        End If
    ElseIf mByWord Then
        If l1 < mWordL Or (l1 = mWordL And c1 < mWordA) Then
            mAL = mWordL: mAC = mWordB
            c1 = WordLeft(l1, Least(c1 + 1, Len(mBuffer.Item(l1))))
        Else
            mAL = mWordL: mAC = mWordA
            If l1 = mWordL And c1 <= mWordB Then c1 = mWordB Else c1 = WordEnd(l1, c1)
        End If
    End If
    If l1 <> mL Or c1 <> mC Then MoveTo l1, c1, True
End Sub

Private Sub Pull_Timer()
    On Error GoTo Fault
    If mPress = 0 Then Pull.Enabled = False Else Pulled
    Exit Sub
Fault:
    Oops "Pull_Timer"
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim l1 As Long, c1 As Long, l2 As Long, c2 As Long, was As Long
    On Error GoTo Fault
    was = mPress
    mPress = 0
    Pull.Enabled = False
    mUpright.Dragged = False: mFlat.Dragged = False: mListBar.Dragged = False
    Select Case was
    Case 2, 3: Draw
    Case 4: l1 = LineAt(Y): MoveTo l1, ColumnAt(mBuffer.Item(l1), X - mGutter + mLeft), False
    Case 5
        Range l1, c1, l2, c2
        If mDropL < l1 Or (mDropL = l1 And mDropC < c1) Or mDropL > l2 Or (mDropL = l2 And mDropC > c2) Then
            If MayChange() Then DropText l1, c1, l2, c2, (Shift And 2) <> 0
        Else
            Draw
        End If
    End Select
    Exit Sub
Fault:
    Oops "UserControl_MouseUp"
End Sub

Private Sub UserControl_MouseLeave()
    On Error GoTo Fault
    If mTipMouse Then HideTip
    Exit Sub
Fault:
    Oops "UserControl_MouseLeave"
End Sub

Private Sub UserControl_MouseCancel()
    On Error GoTo Fault
    mPress = 0
    Pull.Enabled = False
    mUpright.Dragged = False: mFlat.Dragged = False: mListBar.Dragged = False
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseCancel"
End Sub

' Moves (or copies) the selected text to where the mouse let go of it.
Private Sub DropText(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long, ByVal Keep As Boolean)
    Dim t As String, dl As Long, dc As Long
    t = mBuffer.FullPart(L1, C1, L2, C2)
    dl = mDropL: dc = mDropC
    mBuffer.BeginGroup
    If Not Keep Then
        mBuffer.Change L1, C1, L2, C2, ""
        If dl = L2 And dc >= C2 Then
            If L1 = L2 Then dc = dc - (C2 - C1) Else dl = L1: dc = dc - C2 + C1
        ElseIf dl > L2 Then
            dl = dl - (L2 - L1)
        End If
    End If
    mBuffer.Change dl, dc, dl, dc, t, mL, mC
    mAL = dl: mAC = dc
    RaiseEvent Edited
    Settle
    mBuffer.EndGroup
End Sub

Private Sub UserControl_DblClick()
    Dim t As String, here As Long, before As Long
    On Error GoTo Fault
    If mPressY < mHeadHigh Or mPressX < mGutter - Dp(6) Or mPressX >= mWide - BarWide Or mPressY >= mHigh - BarWide Or mPurpose <> 0 Then Exit Sub
    t = mBuffer.Item(mL)
    mWordL = mL
    here = KindOf(Mid$(t, mC + 1, 1))
    If mC > 0 Then before = KindOf(Mid$(t, mC, 1))
    mWordA = mC: mWordB = mC
    If here <> 0 Then mWordB = WordEnd(mL, mC)
    If before <> 0 And (before = here Or here = 0) Then mWordA = WordLeft(mL, mC)
    mPress = 1: mByWord = True
    mAL = mL: mAC = mWordA: mC = mWordB
    Draw
    RaiseEvent CaretMoved
    Exit Sub
Fault:
    Oops "UserControl_DblClick"
End Sub

Private Sub UserControl_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    On Error GoTo Fault
    If mPurpose <> 0 Then
        mListBar.Value = mListTop - Delta * 3
        mListTop = mListBar.Value
    ElseIf (Shift And 1) <> 0 Then
        mLeft = Most(mLeft - Delta * 6 * mCw, 0)
    Else
        mTop = Most(mTop - Delta * 3, 0)
        mTip = ""
    End If
    Measure
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseWheel"
End Sub

' The overview was clicked or its mark is pulled.
Private Sub Map_Scrolled(ByVal Top As Long)
    On Error GoTo Fault
    If Top = mTop Then Exit Sub
    mTop = Top
    mTip = ""
    Measure
    Draw
    Exit Sub
Fault:
    Oops "Map_Scrolled"
End Sub

Private Sub Map_Rolled(ByVal Delta As Single)
    Map_Scrolled Most(mTop - Delta * 3, 0)
End Sub

Private Sub Map_Pressed()
    On Error GoTo Fault
    CloseList
    If Not mHasFocus Then UserControl.SetFocus
    Exit Sub
Fault:
    Oops "Map_Pressed"
End Sub

Private Sub UserControl_MouseTilt(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    On Error GoTo Fault
    mLeft = Most(mLeft + Delta * 6 * mCw, 0)
    Measure
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseTilt"
End Sub

Private Sub UserControl_MouseHover(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim l1 As Long, x1 As Long, t As String, k As Long
    On Error GoTo Fault
    If Button <> 0 Or mPurpose <> 0 Or X < mGutter Or X >= mWide - BarWide Or Y < mHeadHigh Or Y >= mHigh - BarWide Then Exit Sub
    l1 = mTop + (Y - mHeadHigh) \ mRowHigh
    If l1 >= mBuffer.Count Then Exit Sub
    t = mBuffer.Item(l1)
    x1 = X - mGutter + mLeft
    If x1 > XOf(t, Len(t)) Then Exit Sub
    RaiseEvent Hovered(l1, ColumnAt(t, Most(x1 - mCw \ 2, 0)))
    If mTip <> "" And mTipMouse Then
        mTipL = l1: mTipA = ColumnAt(t, Most(x1 - mCw \ 2, 0)): mTipB = mTipA + 1
        k = KindOf(Mid$(t, mTipB, 1))
        Do While mTipA > 0
            If KindOf(Mid$(t, mTipA, 1)) <> k Then Exit Do
            mTipA = mTipA - 1
        Loop
        Do While mTipB < Len(t)
            If KindOf(Mid$(t, mTipB + 1, 1)) <> k Then Exit Do
            mTipB = mTipB + 1
        Loop
    End If
    Exit Sub
Fault:
    Oops "UserControl_MouseHover"
End Sub

Private Sub UserControl_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    On Error GoTo Fault
    RaiseEvent MenuAsked
    Exit Sub
Fault:
    Oops "UserControl_ContextMenu"
End Sub

Private Sub UserControl_Resize()
    On Error GoTo Fault
    mPurpose = 0
    Measure
    Draw
    Exit Sub
Fault:
    Oops "UserControl_Resize"
End Sub

Private Sub UserControl_Show()
    On Error GoTo Fault
    Measure
    Draw
    Exit Sub
Fault:
    Oops "UserControl_Show"
End Sub
