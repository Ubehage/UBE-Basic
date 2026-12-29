Attribute VB_Name = "Checker"
' The check of a project while the user writes, on a thread of its own (ide/DESIGN.md "One program"). Begin and Done are called by the window only.
Option Explicit

Private mWork As Thread
Private mFile As String
Private mLinux As Boolean
Private mFound As Compilation
Private mSaid As String
Private mFor As Long                  ' the number that CheckBegin got

' Starts a check of the project; Mark comes back with the answer. False: one is still at work.
Public Function CheckBegin(ByVal Project As ProjectDoc, ByVal Mark As Long) As Boolean
    Dim d As ModuleDoc
    If Not mWork Is Nothing Then Exit Function
    ForgetTexts
    mFile = Project.PlaceForCompiler
    If Project.Dirty Or Project.Path = "" Then PutText mFile, Project.FileText()
    For Each d In Project.Docs
        If d.Dirty Then PutText d.PlaceForCompiler, d.FileText()
    Next
    mLinux = (PathSeparator() = "/")
    mFor = Mark
    Set mFound = Nothing
    Set mWork = CallNew CheckNow()
    CheckBegin = True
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
End Sub
