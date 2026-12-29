Attribute VB_Name = "Making"
' The compiler in a process of its own: the IDE starts itself (ide/DESIGN.md "One program").
Option Explicit

Private mProcess As LongPtr
Private mFolder As String          ' where the texts and the messages are
Private mLeft As String            ' the folder of a compiler that was stopped, until it can be removed

Private Function JobFolder() As String
    JobFolder = JoinPath(StateFolder(), "make-" & ProcessId())
End Function

' Starts the compiler. "" or why it cannot be started.
Public Function MakeBegin(ByVal From As Session, ByVal Project As ProjectDoc, ByVal Output As String, ByVal ForLinux As Boolean, ByVal Debugging As Boolean) As String
    Dim args As String, texts As String, id As Long, exe As String
    On Error GoTo Failed
    mFolder = JobFolder()
    If FolderExists(mFolder) Then RemoveFolder mFolder
    MakeFolder mFolder
    texts = From.TextsFor(Project, mFolder)
    args = "-ube """ & Project.PlaceForCompiler & """ """ & Output & """" & IIf(Project.IsBare, "", " -target " & IIf(ForLinux, "linux", "windows")) & " -log """ & JoinPath(mFolder, "log.txt") & """"
    If Debugging Then args = args & " -debug"
    If texts <> "" Then args = args & " -texts """ & texts & """"
    exe = JoinPath(App.Path, App.EXEName)
    If PathSeparator() = "\" And LCase$(Right$(exe, 4)) <> ".exe" Then exe = exe & ".exe"
    mProcess = PortStart(exe, args, FolderPart(Project.PlaceForCompiler), "", id)
    If mProcess = 0 Then MakeBegin = exe & " cannot be started"
    Exit Function
Failed:
    MakeBegin = Err.Description
End Function

Public Property Get MakeRuns() As Boolean
    MakeRuns = (mProcess <> 0)
End Property

' True once when it has ended: its messages, a line for each, and its exit code (0: made).
Public Function MakeDone(ByRef Said As String, ByRef Code As Long) As Boolean
    Dim enc As Long
    If mProcess = 0 Then Exit Function
    If Not PortEnded(mProcess, Code) Then Exit Function
    PortClose mProcess
    mProcess = 0
    On Error Resume Next
    Said = LoadText(JoinPath(mFolder, "log.txt"), enc)
    RemoveFolder mFolder
    MakeDone = True
End Function

' The user does not want to wait.
Public Sub MakeStop()
    Dim s As String, enc As Long
    If mProcess = 0 Then Exit Sub
    PortKill mProcess
    PortClose mProcess
    mProcess = 0
    On Error Resume Next
    s = LoadText(JoinPath(mFolder, "log.txt"), enc)
    If Left$(s, 5) = "work " Then mLeft = Replace(Left$(s, InStr(s & vbLf, vbLf) - 1), vbCr, ""): mLeft = Mid$(mLeft, 6)
    RemoveFolder mFolder
End Sub

' Now and then: removes what a stopped compiler left.
Public Sub MakeTidy()
    If mLeft = "" Then Exit Sub
    On Error Resume Next
    If FolderExists(JoinPath(mLeft, "stub")) Then RemoveFolder JoinPath(mLeft, "stub")
    RemoveFolder mLeft
    If Not FolderExists(mLeft) Then mLeft = ""
End Sub
