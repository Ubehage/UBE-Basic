VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TextBuffer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The text of a file in lines, with unlimited undo (ide/DESIGN.md "Texts"). Lines count from 0, columns from 0 (before the first letter).
Option Explicit

' Lines First to First + Removed - 1 became Added lines.
Public Event Changed(ByVal First As Long, ByVal Removed As Long, ByVal Added As Long)
Public Event MarksChanged()

Public Head As String              ' what comes before the first line that is seen, with its line ends
Public HeadLines As Long
Public Encoding As Long            ' ENC_ (IdeFiles)

Private mPool() As String          ' the lines, in no order
Private mEnds() As String          ' their line ends
Private mMarks() As Long
Private mFree() As Long
Private mFreeCount As Long
Private mAt() As Long              ' line k is mPool(mAt(k))
Private mCount As Long
Private mUsed As Long
Private mEnd As String             ' the line end of new lines
Private mVersion As Long           ' another one after every change

Private Type Step
    L1 As Long
    C1 As Long
    Gone As String
    Came As String
    Group As Long
    CaretL As Long
    CaretC As Long
End Type
Private mSteps() As Step
Private mStepCount As Long
Private mNow As Long               ' the steps before it are done
Private mSavedAt As Long           ' mNow when it was saved; -1: that state cannot be reached any more
Private mGroup As Long
Private mDepth As Long
Private mTyping As Boolean         ' the last step was typing: the next letter joins it

Private Sub Class_Initialize()
    ReDim mPool(0 To 63): ReDim mEnds(0 To 63): ReDim mMarks(0 To 63): ReDim mFree(0 To 63): ReDim mAt(0 To 63)
    ReDim mSteps(0 To 63)
    mEnd = vbCrLf
    mCount = 1
    mUsed = 1
End Sub

' ---------------------------------------------------------------- the lines

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Item(ByVal Index As Long) As String
    If Index >= 0 And Index < mCount Then Item = mPool(mAt(Index))
End Property

Public Property Get Version() As Long
    Version = mVersion
End Property

Public Property Get Mark(ByVal Index As Long) As Long
    If Index >= 0 And Index < mCount Then Mark = mMarks(mAt(Index))
End Property

Public Property Let Mark(ByVal Index As Long, ByVal Bits As Long)
    If Index < 0 Or Index >= mCount Then Exit Property
    If mMarks(mAt(Index)) = Bits Then Exit Property
    mMarks(mAt(Index)) = Bits
    RaiseEvent MarksChanged
End Property

Private Function NewLine(ByVal Text As String, ByVal Ending As String) As Long
    If mFreeCount > 0 Then
        mFreeCount = mFreeCount - 1
        NewLine = mFree(mFreeCount)
    Else
        If mUsed > UBound(mPool) Then ReDim Preserve mPool(0 To 2 * mUsed): ReDim Preserve mEnds(0 To 2 * mUsed): ReDim Preserve mMarks(0 To 2 * mUsed)
        NewLine = mUsed
        mUsed = mUsed + 1
    End If
    mPool(NewLine) = Text
    mEnds(NewLine) = Ending
    mMarks(NewLine) = 0
End Function

Private Sub DropLine(ByVal P As Long)
    If mFreeCount > UBound(mFree) Then ReDim Preserve mFree(0 To 2 * mFreeCount)
    mFree(mFreeCount) = P
    mFreeCount = mFreeCount + 1
    mPool(P) = ""
End Sub

' Takes a whole text: all lines, nothing to undo.
Public Sub Take(ByVal Text As String)
    Dim a As Long, p As Long, q As Long, n As Long, ending As String, crs As Long, lfs As Long
    mUsed = 0: mCount = 0: mFreeCount = 0
    mStepCount = 0: mNow = 0: mSavedAt = 0: mTyping = False
    a = 1
    n = Len(Text)
    Do
        ' the next line end: CR LF, LF or CR
        p = InStr(a, Text, vbLf)
        If q < a And q >= 0 Then q = InStr(a, Text, vbCr): If q = 0 Then q = -1
        If q > 0 And (q < p Or p = 0) Then
            If p = q + 1 Then ending = vbCrLf Else ending = vbCr
            p = q
        ElseIf p > 0 Then
            ending = vbLf
        Else
            ending = "": p = n + 1
        End If
        If mCount > UBound(mAt) Then ReDim Preserve mAt(0 To 2 * mCount)
        mAt(mCount) = NewLine(Mid$(Text, a, p - a), ending)
        mCount = mCount + 1
        If ending = "" Then Exit Do
        If ending = vbCrLf Then crs = crs + 1 Else If ending = vbLf Then lfs = lfs + 1
        a = p + Len(ending)
    Loop
    If lfs > crs Then mEnd = vbLf Else mEnd = vbCrLf
    mVersion = mVersion + 1
    RaiseEvent Changed(0, 1, mCount)
End Sub

Public Property Let LineEnd(ByVal Text As String)
    mEnd = Text
End Property

Public Property Get LineEnd() As String
    LineEnd = mEnd
End Property

' The whole text, without the head.
Public Function Whole() As String
    Dim sb As TextBuilder, k As Long
    Set sb = New TextBuilder
    For k = 0 To mCount - 1
        sb.Append mPool(mAt(k))
        sb.Append mEnds(mAt(k))
    Next
    Whole = sb.ToText()
End Function

Public Function Part(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long) As String
    Dim sb As TextBuilder, k As Long
    If L1 = L2 Then Part = Mid$(Item(L1), C1 + 1, C2 - C1): Exit Function
    Set sb = New TextBuilder
    sb.Append Mid$(Item(L1), C1 + 1)
    For k = L1 + 1 To L2
        sb.Append vbCrLf
        If k < L2 Then sb.Append Item(k) Else sb.Append Left$(Item(k), C2)
    Next
    Part = sb.ToText()
End Function

' ---------------------------------------------------------------- changes

' Replaces the text from (L1, C1) to (L2, C2) by Text; EndL, EndC: where the new text ends. Typing: it may join the step before.
Public Sub Change(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long, ByVal Text As String, _
    Optional ByRef EndL As Long, Optional ByRef EndC As Long, Optional ByVal Typing As Boolean)
    Dim gone As String, k As Long
    If InStr(Text, vbCr) > 0 Or InStr(Text, vbLf) > 0 Then Text = Replace(Replace(Replace(Text, vbCrLf, vbLf), vbCr, vbLf), vbLf, vbCrLf)
    gone = Part(L1, C1, L2, C2)
    If gone = Text Then EndL = L2: EndC = C2: Exit Sub
    If mNow < mStepCount And mSavedAt > mNow Then mSavedAt = -1
    mStepCount = mNow
    If Typing And mTyping And gone = "" And mStepCount > 0 And mSavedAt <> mNow Then
        k = mStepCount - 1
        If mSteps(k).L1 = L1 And mSteps(k).Gone = "" And mSteps(k).C1 + Len(mSteps(k).Came) = C1 And InStr(mSteps(k).Came, vbLf) = 0 And Text <> " " Then
            mSteps(k).Came = mSteps(k).Came & Text
            DoChange L1, C1, L2, C2, Text, EndL, EndC
            Exit Sub
        End If
    End If
    If mStepCount > UBound(mSteps) Then ReDim Preserve mSteps(0 To 2 * mStepCount)
    If mDepth = 0 Then mGroup = mGroup + 1
    With mSteps(mStepCount)
        .L1 = L1: .C1 = C1
        .Gone = gone
        .Came = Text
        .Group = mGroup
        .CaretL = L2: .CaretC = C2
    End With
    mStepCount = mStepCount + 1
    mNow = mStepCount
    mTyping = Typing And InStr(Text, vbLf) = 0
    DoChange L1, C1, L2, C2, Text, EndL, EndC
End Sub

' What is changed until EndGroup is one step for the user.
Public Sub BeginGroup()
    If mDepth = 0 Then mGroup = mGroup + 1
    mDepth = mDepth + 1
End Sub

Public Sub EndGroup()
    If mDepth > 0 Then mDepth = mDepth - 1
    mTyping = False
End Sub

Public Sub StopTyping()
    mTyping = False
End Sub

Private Sub DoChange(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long, ByVal Text As String, ByRef EndL As Long, ByRef EndC As Long)
    Dim rows() As String, n As Long, old As Long, k As Long, front As String, rear As String, lastEnd As String, shift As Long
    front = Left$(Item(L1), C1)
    rear = Mid$(Item(L2), C2 + 1)
    lastEnd = mEnds(mAt(L2))
    If Text = "" Then ReDim rows(0 To 0) Else rows = Split(Text, vbCrLf)
    n = UBound(rows)
    old = L2 - L1
    shift = n - old
    If mCount + shift > UBound(mAt) Then ReDim Preserve mAt(0 To 2 * (mCount + shift))
    For k = L1 + 1 To L2
        DropLine mAt(k)
    Next
    If shift > 0 Then
        For k = mCount - 1 To L2 + 1 Step -1
            mAt(k + shift) = mAt(k)
        Next
    ElseIf shift < 0 Then
        For k = L2 + 1 To mCount - 1
            mAt(k + shift) = mAt(k)
        Next
    End If
    mCount = mCount + shift
    EndL = L1 + n
    EndC = Len(rows(n))
    If n = 0 Then EndC = EndC + C1
    For k = 1 To n
        mAt(L1 + k) = NewLine(rows(k), mEnd)
    Next
    If n > 0 Then
        ' a whole line put in before it pushes the line down, with its marks
        If C1 = 0 And old = 0 And rows(n) = "" And mMarks(mAt(L1)) <> 0 Then mMarks(mAt(L1 + n)) = mMarks(mAt(L1)): mMarks(mAt(L1)) = 0
    End If
    mPool(mAt(L1)) = front & rows(0)
    If n > 0 Or old > 0 Then mEnds(mAt(L1)) = mEnd
    mPool(mAt(L1 + n)) = mPool(mAt(L1 + n)) & rear
    mEnds(mAt(L1 + n)) = lastEnd
    mVersion = mVersion + 1
    RaiseEvent Changed(L1, old + 1, n + 1)
End Sub

Public Property Get CanUndo() As Boolean
    CanUndo = mNow > 0
End Property

Public Property Get CanRedo() As Boolean
    CanRedo = mNow < mStepCount
End Property

' Takes back the last step; L, C: where the cursor goes.
Public Function Undo(ByRef L As Long, ByRef C As Long) As Boolean
    Dim g As Long, el As Long, ec As Long
    If mNow = 0 Then Exit Function
    mTyping = False
    g = mSteps(mNow - 1).Group
    Do While mNow > 0
        With mSteps(mNow - 1)
            If .Group <> g Then Exit Do
            Reach .L1, .C1, .Came, el, ec
            DoChange .L1, .C1, el, ec, .Gone, L, C
            L = .CaretL: C = .CaretC
        End With
        mNow = mNow - 1
    Loop
    Undo = True
End Function

Public Function Redo(ByRef L As Long, ByRef C As Long) As Boolean
    Dim g As Long, el As Long, ec As Long
    If mNow = mStepCount Then Exit Function
    mTyping = False
    g = mSteps(mNow).Group
    Do While mNow < mStepCount
        With mSteps(mNow)
            If .Group <> g Then Exit Do
            Reach .L1, .C1, .Gone, el, ec
            DoChange .L1, .C1, el, ec, .Came, L, C
        End With
        mNow = mNow + 1
    Loop
    Redo = True
End Function

' Where a text ends that begins at (L, C).
Private Sub Reach(ByVal L As Long, ByVal C As Long, ByVal Text As String, ByRef EndL As Long, ByRef EndC As Long)
    Dim n As Long, p As Long, last As Long
    p = InStr(Text, vbCrLf)
    Do While p > 0
        n = n + 1
        last = p + 1
        p = InStr(p + 2, Text, vbCrLf)
    Loop
    EndL = L + n
    If n = 0 Then EndC = C + Len(Text) Else EndC = Len(Text) - last
End Sub

' ---------------------------------------------------------------- saved or not

Public Property Get Dirty() As Boolean
    Dirty = (mSavedAt <> mNow)
End Property

Public Sub Saved()
    mSavedAt = mNow
    mTyping = False
End Sub

' The state on the disk is another one, whatever is undone (a text from the recovery).
Public Sub NeverSaved()
    mSavedAt = -1
End Sub
