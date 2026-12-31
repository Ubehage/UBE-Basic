VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MistakeBook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What the Errors pane lists (ide/DESIGN.md "The Errors pane"): the messages of every compilation, each a row of its own, the newest last; and after
' them those that only the check behind the editor has found, which are there as long as they are true.
Option Explicit

Private Type Mistake
    Id As Long
    Stamp As String                ' the time of its compilation
    Kind As Long                   ' 1 error, 2 warning, 0 a compilation without errors
    Text As String
    Path As String
    File As String                 ' the name that is shown
    Owner As String                ' the project it was compiled or checked for
    InFile As Long                 ' the line as the compiler counts; for a file that no editor has
    Trail As LineTrail             ' where it is now, in the editor's text
    Place As Long
    IsNew As Boolean               ' of the newest compilation and, as far as known, still true
    IsLive As Boolean              ' of the check
End Type
Public Limit As Long               ' more rows than this are not kept: the oldest go
Private mRow() As Mistake
Private mCount As Long
Private mNext() As Mistake         ' what comes now
Private mNextCount As Long
Private mIsCheck As Boolean
Private mOwner As String
Private mBatch As Long             ' the first row of the newest compilation
Private mTrails As Collection
Private mLastId As Long

Private Sub Class_Initialize()
    Limit = 1000
    Clear
End Sub

Public Sub Clear()
    ReDim mRow(0 To 31): ReDim mNext(0 To 31)
    mCount = 0: mNextCount = 0: mBatch = 0
    Set mTrails = New Collection
End Sub

' ---------------------------------------------------------------- what comes

' The messages of a compilation follow, or (IsCheck) of the check behind the editor.
Public Sub Begin(ByVal IsCheck As Boolean, ByVal Owner As String)
    mIsCheck = IsCheck
    mOwner = Owner
    mNextCount = 0
End Sub

' Line: in the text Buffer, from 0; without a buffer InFile counts.
Public Sub Add(ByVal Kind As Long, ByVal Text As String, ByVal Path As String, ByVal File As String, ByVal InFile As Long, ByVal Buffer As TextBuffer, ByVal Line As Long)
    If mNextCount > UBound(mNext) Then ReDim Preserve mNext(0 To 2 * mNextCount)
    With mNext(mNextCount)
        .Kind = Kind: .Text = Text: .Path = Path: .File = File: .InFile = InFile: .Owner = mOwner
        Set .Trail = Nothing
        If Not Buffer Is Nothing Then Set .Trail = TrailOf(Buffer): .Place = .Trail.Add(Line)
    End With
    mNextCount = mNextCount + 1
End Sub

' That was all; Stamp: the time. Note: what a row says when there was no error ("": none). True: the list is another one now.
Public Function Finish(ByVal Stamp As String, ByVal Note As String) As Boolean
    Dim k As Long
    If mIsCheck Then
        Finish = TakeCheck(Stamp)
    Else
        DropLive
        For k = 0 To mCount - 1: mRow(k).IsNew = False: Next
        mBatch = mCount
        For k = 0 To mNextCount - 1
            If mNext(k).Kind = 1 Then Note = ""
        Next
        If Note <> "" Then Add 0, Note, "", "", 0, Nothing, 0
        For k = 0 To mNextCount - 1
            Append mNext(k), Stamp, False
        Next
        Finish = True
    End If
    mNextCount = 0
    DropOldest
End Function

' What the check says is compared with the newest compilation: that keeps its rows, and they are new only while they are true. What only the check knows stands behind them.
Private Function TakeCheck(ByVal Stamp As String) As Boolean
    Dim used() As Boolean, k As Long, i As Long, wrong As Boolean, isTrue As Boolean, first As Long, same As Boolean, rest As Long
    ReDim used(0 To mNextCount)
    For i = 0 To mNextCount - 1
        If mNext(i).Kind = 1 Then wrong = True
    Next
    first = mCount
    For k = mBatch To mCount - 1
        If mRow(k).IsLive Then first = k: Exit For
        If mRow(k).Kind = 0 Then
            isTrue = mRow(k).IsNew And Not wrong
        ElseIf mRow(k).Path = "" Or mRow(k).Owner <> mOwner Then
            isTrue = mRow(k).IsNew                 ' (a missing tool, another project: the check does not know)
        Else
            isTrue = False
            For i = 0 To mNextCount - 1
                If Not used(i) Then If IsSame(mRow(k), mNext(i)) Then used(i) = True: isTrue = True: PutPlace mRow(k), mNext(i): Exit For
            Next
        End If
        If mRow(k).IsNew <> isTrue Then mRow(k).IsNew = isTrue: TakeCheck = True
    Next
    ' the rest: the same as last time, or others
    For i = 0 To mNextCount - 1
        If Not used(i) Then rest = rest + 1
    Next
    same = (rest = mCount - first)
    k = first
    For i = 0 To mNextCount - 1
        If same And Not used(i) Then
            If Not IsSame(mRow(k), mNext(i)) Then same = False
            k = k + 1
        End If
    Next
    If same Then
        k = first
        For i = 0 To mNextCount - 1
            If Not used(i) Then PutPlace mRow(k), mNext(i): k = k + 1
        Next
        Exit Function
    End If
    TakeCheck = True
    DropLive
    For i = 0 To mNextCount - 1
        If Not used(i) Then Append mNext(i), Stamp, True
    Next
End Function

' (at another place the same words are another mistake)
Private Function IsSame(ByRef A As Mistake, ByRef B As Mistake) As Boolean
    If A.Kind <> B.Kind Then Exit Function
    If A.Text <> B.Text Or A.Path <> B.Path Then Exit Function
    If A.Trail Is Nothing Or B.Trail Is Nothing Then
        IsSame = (A.InFile = B.InFile)
    Else
        IsSame = (A.Trail.LineNow(A.Place) = B.Trail.LineNow(B.Place))
    End If
End Function

Private Sub PutPlace(ByRef Row As Mistake, ByRef From As Mistake)
    If Not Row.Trail Is Nothing Then Row.Trail.Drop Row.Place
    Set Row.Trail = From.Trail
    Row.Place = From.Place
    Row.InFile = From.InFile
End Sub

Private Sub Append(ByRef What As Mistake, ByVal Stamp As String, ByVal Live As Boolean)
    If mCount > UBound(mRow) Then ReDim Preserve mRow(0 To 2 * mCount)
    mLastId = mLastId + 1
    mRow(mCount) = What
    mRow(mCount).Id = mLastId
    mRow(mCount).Stamp = Stamp
    mRow(mCount).IsNew = True
    mRow(mCount).IsLive = Live
    mCount = mCount + 1
End Sub

Private Sub DropLive()
    Do While mCount > 0
        If Not mRow(mCount - 1).IsLive Then Exit Do
        mCount = mCount - 1
        LetGo mRow(mCount)
    Loop
End Sub

Private Sub DropOldest()
    Dim n As Long, k As Long
    ' (of one compilation with more than that the first ones are worth more)
    Do While mCount - mBatch > Limit
        mCount = mCount - 1
        LetGo mRow(mCount)
    Loop
    n = mCount - Limit
    If n <= 0 Then Exit Sub
    For k = 0 To n - 1: LetGo mRow(k): Next
    For k = n To mCount - 1: mRow(k - n) = mRow(k): Next
    For k = mCount - n To mCount - 1: Set mRow(k).Trail = Nothing: Next
    mCount = mCount - n
    mBatch = mBatch - n
End Sub

Private Sub LetGo(ByRef Row As Mistake)
    Dim k As Long
    If Row.Trail Is Nothing Then Exit Sub
    Row.Trail.Drop Row.Place
    If Row.Trail.Used = 0 Then
        For k = 1 To mTrails.Count
            If mTrails(k) Is Row.Trail Then mTrails.Remove k: Exit For
        Next
    End If
    Set Row.Trail = Nothing
End Sub

Private Function TrailOf(ByVal Buffer As TextBuffer) As LineTrail
    Dim t As LineTrail
    For Each t In mTrails
        If t.Buffer Is Buffer Then Set TrailOf = t: Exit Function
    Next
    Set t = New LineTrail
    Set t.Buffer = Buffer
    mTrails.Add t
    Set TrailOf = t
End Function

' ---------------------------------------------------------------- what is there

Public Property Get Count() As Long
    Count = mCount
End Property

' The first row of the newest compilation (of the check, when that has found something), and the first error among them; -1: none.
Public Property Get FirstNew() As Long
    Dim k As Long
    FirstNew = -1
    For k = mBatch To mCount - 1
        If mRow(k).IsNew Then FirstNew = k: Exit Property
    Next
End Property

Public Property Get FirstError() As Long
    Dim k As Long
    FirstError = -1
    For k = mBatch To mCount - 1
        If mRow(k).IsNew And mRow(k).Kind = 1 Then FirstError = k: Exit Property
    Next
End Property

Public Property Get Id(ByVal Index As Long) As Long
    Id = mRow(Index).Id
End Property

Public Property Get Stamp(ByVal Index As Long) As String
    Stamp = mRow(Index).Stamp
End Property

Public Property Get Kind(ByVal Index As Long) As Long
    Kind = mRow(Index).Kind
End Property

Public Property Get Text(ByVal Index As Long) As String
    Text = mRow(Index).Text
End Property

Public Property Get Path(ByVal Index As Long) As String
    Path = mRow(Index).Path
End Property

Public Property Get File(ByVal Index As Long) As String
    File = mRow(Index).File
End Property

Public Property Get IsNew(ByVal Index As Long) As Boolean
    IsNew = mRow(Index).IsNew
End Property

Public Property Get InFile(ByVal Index As Long) As Long
    InFile = mRow(Index).InFile
End Property

' From 0, as the text is now; -1: no editor has it.
Public Property Get LineNow(ByVal Index As Long) As Long
    If mRow(Index).Trail Is Nothing Then LineNow = -1 Else LineNow = mRow(Index).Trail.LineNow(mRow(Index).Place)
End Property

Public Property Get Buffer(ByVal Index As Long) As TextBuffer
    If Not mRow(Index).Trail Is Nothing Then Set Buffer = mRow(Index).Trail.Buffer
End Property

' True once after lines have moved.
Public Function HasMoved() As Boolean
    Dim t As LineTrail
    For Each t In mTrails
        If t.HasMoved() Then HasMoved = True
    Next
End Function
