Attribute VB_Name = "Checker"
' The check of a project while the user writes, on a thread of its own (ide/DESIGN.md "One program"). Begin and Done are called by the window only.
Option Explicit

Private mWork As Thread
Private mFile As String
Private mLinux As Boolean
Private mFound As Compilation
Private mSaid As String
Private mPieces() As String           ' what the files with pieces have: the number of the pieces and the module's path
Private mHasPieces As Boolean
Private mFor As Long                  ' the number that CheckBegin got

' Starts a check of the project; Mark comes back with the answer. False: one is still at work.
Public Function CheckBegin(ByVal Project As ProjectDoc, ByVal Mark As Long) As Boolean
    Dim d As ModuleDoc, n As Long
    If Not mWork Is Nothing Then Exit Function
    ForgetTexts
    If Not mHasPieces Then ReDim mPieces(0 To 15): mHasPieces = True
    mFile = Project.PlaceForCompiler
    If Project.Dirty Or Project.Path = "" Then PutText mFile, Project.FileText()
    For Each d In Project.Docs
        If d.Dirty Then
            PutText d.PlaceForCompiler, d.FileText()
            n = n + 1
            PutPieces d, n
        End If
    Next
    mLinux = (PathSeparator() = "/")
    mFor = Mark
    Set mFound = Nothing
    Set mWork = CallNew CheckNow()
    CheckBegin = True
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

' The file with the pieces, as the compiler names it.
Public Function PlaceBeside(ByVal Doc As ModuleDoc) As String
    PlaceBeside = Left$(Doc.PlaceForCompiler, Len(Doc.PlaceForCompiler) - Len(FilePart(Doc.PlaceForCompiler))) & FilePart(Doc.BinaryPath)
End Function

Public Sub CheckNow()
    mSaid = Analyse(mFile, mLinux, 4, mFound)
End Sub

Public Property Get CheckRuns() As Boolean
    CheckRuns = Not mWork Is Nothing
End Property

' True once when a check is done: its messages (a line for each), its mark, and what the names mean (Nothing when it did not come so far).
Public Function CheckDone(ByRef Said As String, ByRef Mark As Long, ByRef Found As Compilation) As Boolean
    If mWork Is Nothing Then Exit Function
    If mWork.Running Then Exit Function
    Set mWork = Nothing
    Said = mSaid: Mark = mFor
    Set Found = mFound
    Set mFound = Nothing
    CheckDone = True
End Function

' Before the program ends.
Public Sub CheckWait()
    If Not mWork Is Nothing Then mWork.Wait 30000
    Set mWork = Nothing
    ' the files with pieces
    On Error Resume Next
    Kill JoinPath(StateFolder(), "check-" & ProcessId() & "-*.frx")
    mHasPieces = False
End Sub
