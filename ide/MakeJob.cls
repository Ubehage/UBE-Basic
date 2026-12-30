VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MakeJob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The compiler in a process of its own: the IDE starts itself (ide/DESIGN.md "One program"). It ends with the IDE, also when that is ended by force.
Option Explicit

Public Purpose As String           ' of its folder's name: "make"
Private mProcess As LongPtr
Private mFolder As String          ' where the texts and the messages are
Private mLeft As String            ' the folder of a compiler that was stopped, until it can be removed

Private Function JobFolder() As String
    JobFolder = JoinPath(StateFolder(), Purpose & "-" & ProcessId())
End Function

' Starts the compiler. Options: more of them, as they are written. Instead: the text that counts as that of the project's file. Moved, Parts: what the compiler's options -moved and -parts are to read. "" or why it cannot be started.
Public Function Begin(ByVal From As Session, ByVal Project As ProjectDoc, ByVal Output As String, ByVal ForLinux As Boolean, ByVal Options As String, Optional ByVal Instead As String, _
    Optional ByVal Moved As String, Optional ByVal Parts As String) As String
    Dim args As String, texts As String, id As Long, exe As String, enc As Long
    On Error GoTo Failed
    mFolder = JobFolder()
    If FolderExists(mFolder) Then RemoveFolder mFolder
    MakeFolder mFolder
    texts = From.TextsFor(Project, mFolder, Instead)
    args = "-ube """ & Project.PlaceForCompiler & """ """ & Output & """" & IIf(Project.IsBare, "", " -target " & IIf(ForLinux, "linux", "windows")) & " -log """ & JoinPath(mFolder, "log.txt") & """"
    If Options <> "" Then args = args & " " & Options
    If texts <> "" Then args = args & " -texts """ & texts & """"
    If Moved <> "" Then
        enc = ENC_UTF8
        Moved = SaveText(JoinPath(mFolder, "moved.txt"), Moved, enc)
        args = args & " -moved """ & JoinPath(mFolder, "moved.txt") & """"
    End If
    If Parts <> "" Then
        enc = ENC_UTF8
        Parts = SaveText(JoinPath(mFolder, "parts.txt"), Parts, enc)
        args = args & " -parts """ & JoinPath(mFolder, "parts.txt") & """"
    End If
    exe = JoinPath(App.Path, App.EXEName)
    If PathSeparator() = "\" And LCase$(Right$(exe, 4)) <> ".exe" Then exe = exe & ".exe"
    mProcess = PortStart(exe, args, FolderPart(Project.PlaceForCompiler), "", id, True)
    If mProcess = 0 Then Begin = exe & " cannot be started"
    Exit Function
Failed:
    Begin = Err.Description
End Function

Public Property Get Runs() As Boolean
    Runs = (mProcess <> 0)
End Property

' True once when it has ended: its messages, a line for each, and its exit code (0: made).
Public Function Done(ByRef Said As String, ByRef Code As Long) As Boolean
    Dim enc As Long
    If mProcess = 0 Then Exit Function
    If Not PortEnded(mProcess, Code) Then Exit Function
    PortClose mProcess
    mProcess = 0
    On Error Resume Next
    Said = LoadText(JoinPath(mFolder, "log.txt"), enc)
    RemoveFolder mFolder
    Done = True
End Function

' The user does not want to wait. (What the compiler has started itself ends soon; its folder goes in Tidy.)
Public Sub Cancel()
    Dim s As String, enc As Long
    If mProcess = 0 Then Exit Sub
    PortKill mProcess
    PortClose mProcess
    mProcess = 0
    On Error Resume Next
    s = LoadText(JoinPath(mFolder, "log.txt"), enc)
    mLeft = WorkOf(s)
    RemoveFolder mFolder
End Sub

' Now and then: removes what a stopped compiler left.
Public Sub Tidy()
    If mLeft = "" Then Exit Sub
    On Error Resume Next
    If FolderExists(JoinPath(mLeft, "stub")) Then RemoveFolder JoinPath(mLeft, "stub")
    RemoveFolder mLeft
    If Not FolderExists(mLeft) Then mLeft = ""
End Sub
