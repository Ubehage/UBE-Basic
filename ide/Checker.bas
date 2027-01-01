Attribute VB_Name = "Checker"
' The check of a project while the user writes, on a thread of its own (ide/DESIGN.md "One program"). Begin and Done are called by the window only.
Option Explicit

' A component that the check describes first, or (File "") knows already.
Private Type ToDescribe
    ProjectFile As String
    KnownAs As String
    File As String
    Row As String
    From As String
    IsDone As Boolean
End Type

Private mWork As Thread
Private mFile As String
Private mLinux As Boolean
Private mFound As Compilation
Private mSaid As String
Private mPieces() As String           ' what the files with pieces have: the number of the pieces and the module's path
Private mHasPieces As Boolean
Private mFor As Long                  ' the number that CheckBegin got
Private mHad As String                ' the declarations that the program has that is on, and what it cannot take of those of the text (ChangeJudge)
Private mProblems As String
Private mParts As Collection          ' the rows of the components of the group that are described, by the project's file,
Private mMadeFrom As Collection       ' and what they were described from
Private mDescribed As Long            ' the files that were written for it
Private mTodo() As ToDescribe         ' for the thread
Private mTodoCount As Long

' Starts a check of the project; Mark comes back with the answer. Had: RunDesk.DeclaresOf. False: one is still at work.
Public Function CheckBegin(ByVal Project As ProjectDoc, ByVal Mark As Long, ByVal Had As String) As Boolean
    Dim n As Long
    If Not mWork Is Nothing Then Exit Function
    ForgetTexts
    If Not mHasPieces Then ReDim mPieces(0 To 15): mHasPieces = True
    mFile = Project.PlaceForCompiler
    PutTextsOf Project, n
    NotePlaces Project, True
    mHad = Had
    Prepare Project, n
    mLinux = (PathSeparator() = "/")
    mFor = Mark
    Set mFound = Nothing
    Set mWork = CallNew CheckNow()
    CheckBegin = True
End Function

' The texts of Project that are open. N: how many there were before.
Private Sub PutTextsOf(ByVal Project As ProjectDoc, ByRef N As Long)
    Dim d As ModuleDoc
    PutText Project.PlaceForCompiler, Project.FileText()
    For Each d In Project.Docs
        If Not d.Buffer Is Nothing Then
            PutText d.PlaceForCompiler, d.FileText()
            N = N + 1
            PutPieces d, N
        End If
    Next
End Sub

' The components of the group that Project uses: those that have changed are described anew, from their texts.
Private Sub Prepare(ByVal Project As ProjectDoc, ByRef N As Long)
    Dim list As Collection, q As ProjectDoc, s As String, before As String
    Set list = ComponentsOf(Project)
    mTodoCount = 0
    ReDim mTodo(0 To list.Count)
    If mParts Is Nothing Then Set mParts = New Collection: Set mMadeFrom = New Collection
    For Each q In list
        s = before & MadeFrom(q)
        before = s
        With mTodo(mTodoCount)
            .ProjectFile = q.PlaceForCompiler
            .KnownAs = ComponentFile(q)
            .File = ""
            .Row = Entry(mParts, .ProjectFile)
            .From = s
            .IsDone = False
            If Entry(mMadeFrom, .ProjectFile) <> s Then
                PutTextsOf q, N
                mDescribed = mDescribed + 1
                .File = JoinPath(StateFolder(), "check-" & ProcessId() & "-" & mDescribed & ".tlb")
            End If
        End With
        mTodoCount = mTodoCount + 1
    Next
End Sub

Private Function Entry(ByVal From As Collection, ByVal Key As String) As String
    On Error Resume Next
    Entry = From(Key)
End Function

' The pictures and lists of a form that is not saved, in a file that is written only when they are others.
Private Sub PutPieces(ByVal Doc As ModuleDoc, ByVal N As Long)
    Dim s As String, name As String
    If Doc.PiecesNo = 0 Then Exit Sub
    name = "check-" & ProcessId() & "-" & N & ".frx"
    s = Doc.PiecesNo & Doc.Path
    If N > UBound(mPieces) Then ReDim Preserve mPieces(0 To 2 * N)
    If mPieces(N) <> s Then s = Doc.PiecesFor(StateFolder(), name): mPieces(N) = Doc.PiecesNo & Doc.Path
    PutFile PlaceBeside(Doc), JoinPath(StateFolder(), name)
End Sub

' The rows for Driver.PutParts of the components of the group that a check has described; the designer's toolbox reads them too.
Public Function PartsKnown() As String
    Dim v As Variant
    If mParts Is Nothing Then Exit Function
    For Each v In mParts
        PartsKnown = PartsKnown & v & vbLf
    Next
End Function

' The file with the pieces, as the compiler names it.
Public Function PlaceBeside(ByVal Doc As ModuleDoc) As String
    PlaceBeside = Left$(Doc.PlaceForCompiler, Len(Doc.PlaceForCompiler) - Len(FilePart(Doc.PlaceForCompiler))) & Doc.PiecesName
End Function

Public Sub CheckNow()
    Dim k As Long, rows As String
    For k = 0 To mTodoCount - 1
        With mTodo(k)
            If .File <> "" Then
                PutParts rows
                .IsDone = DescribeComponent(.ProjectFile, mLinux, 4, .File)
                ' (one with mistakes: as it was)
                If .IsDone Then .Row = .KnownAs & vbTab & .File & vbTab & .ProjectFile
            End If
            If .Row <> "" Then rows = rows & .Row & vbLf
        End With
    Next
    PutParts rows
    mSaid = Analyse(mFile, mLinux, 4, mFound)
    mProblems = ""
    If mHad <> "" Then mProblems = ChangeProblems(mHad, DeclarationsOf(mFound), InStr(mSaid, ": error: ") = 0)
End Sub

' The lines of the modules of Project are at these places now: the messages that come name them so.
Public Sub NotePlaces(ByVal Project As ProjectDoc, Optional ByVal IsCheck As Boolean)
    Dim d As ModuleDoc, p As LinePlaces
    For Each d In Project.Docs
        If d.Buffer Is Nothing Then Set p = Nothing Else Set p = d.Buffer.Places()
        If IsCheck Then Set d.CheckPlaces = p Else Set d.MadePlaces = p
    Next
End Sub

Public Property Get CheckRuns() As Boolean
    CheckRuns = Not mWork Is Nothing
End Property

' True once when a check is done: its messages (a line for each), its mark, what the names mean (Nothing when it did not come so far), and what the program
' that is on cannot take (ChangeJudge.ChangeProblems).
Public Function CheckDone(ByRef Said As String, ByRef Mark As Long, ByRef Found As Compilation, ByRef Problems As String) As Boolean
    If mWork Is Nothing Then Exit Function
    If mWork.Running Then Exit Function
    Set mWork = Nothing
    TakeDescribed
    Said = mSaid: Mark = mFor: Problems = mProblems
    mHad = "": mProblems = ""
    Set Found = mFound
    Set mFound = Nothing
    CheckDone = True
End Function

Private Sub TakeDescribed()
    Dim k As Long, old As String
    On Error Resume Next
    For k = 0 To mTodoCount - 1
        With mTodo(k)
            If .File <> "" Then
                If .IsDone Then
                    old = Entry(mParts, .ProjectFile)
                    If old <> "" Then Kill Split(old, vbTab)(1): mParts.Remove .ProjectFile
                    mParts.Add .Row, .ProjectFile
                End If
                ' (it is not tried again before it changes)
                If Entry(mMadeFrom, .ProjectFile) <> "" Then mMadeFrom.Remove .ProjectFile
                mMadeFrom.Add .From, .ProjectFile
            End If
        End With
    Next
    mTodoCount = 0
End Sub

' Before the program ends.
Public Sub CheckWait()
    If Not mWork Is Nothing Then mWork.Wait 30000
    Set mWork = Nothing
    ' the files with pieces
    On Error Resume Next
    Kill JoinPath(StateFolder(), "check-" & ProcessId() & "-*.frx")
    Kill JoinPath(StateFolder(), "check-" & ProcessId() & "-*.tlb")
    Set mParts = Nothing: Set mMadeFrom = Nothing: Set mFound = Nothing
    mHasPieces = False
End Sub
