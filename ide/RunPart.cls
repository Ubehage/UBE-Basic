VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RunPart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A project that runs in RunDesk: the program, or a component of the group that it uses (ide/DESIGN.md "The components of the group").
Option Explicit

Public Project As ProjectDoc
Public File As String              ' what is made of it for debugging
Public Edit As String              ' the folder with what the compiler keeps of it, for changes
Public KnownAs As String           ' a component: the name of the file that programs know, as on Windows ("Parts.dll")
Public Declares As String          ' the declarations that the program has of it, from the compiler (compiler/ChangeJudge.bas)
Public DeclaresFile As String      ' and where they are
Public Ahead As MakeJob            ' the compiler that makes its changes already, while RunDesk still waits for those of another part
Public Stamp As String             ' of a component that is made and that no patch has changed: what it was made of (StampNow)

' The rows for the compiler's -parts, and (OnlyFiles) for the running program.
Public Property Get Row(ByVal OnlyFiles As Boolean) As String
    If KnownAs = "" Then Exit Property
    Row = KnownAs & vbTab & File
    If Not OnlyFiles Then Row = Row & vbTab & Project.PlaceForCompiler & vbLf: Exit Property
    Row = Row & vbLf
    ' (CreateObject("Parts.Thing") looks for the project's name)
    If LCase$(Left$(KnownAs, Len(KnownAs) - 4)) <> LCase$(Project.Name) Then Row = Row & Project.Name & Right$(KnownAs, 4) & vbTab & File & vbLf
End Property

' All that it is made of now; Others: the rows and stamps of the components before it. "": it cannot be told.
Public Function StampNow(ByVal Others As String) As String
    Dim d As ModuleDoc, p As ProjectDoc, root As String
    If KnownAs = "" Or Project.Setting("Library") <> "" Then Exit Function
    root = FileKey(LibraryFolder()) & PathSeparator()
    For Each p In Work.Projects
        If FileKey(Left$(p.Folder & PathSeparator(), Len(root))) = root Then Exit Function
    Next
    For Each d In Project.Docs
        If d.OpenText() <> "" Then Exit Function
    Next
    StampNow = Others & vbLf & MadeFrom(Project)
End Function

' One of its modules is Doc.
Public Function Has(ByVal Doc As ModuleDoc) As Boolean
    If Not Doc Is Nothing Then Has = (Doc.Project Is Project)
End Function

' There is code in it that the program does not have.
Public Property Get IsChanged() As Boolean
    Dim d As ModuleDoc
    For Each d In Project.Docs
        If Not d.Buffer Is Nothing Then If d.Buffer.IsOther Then IsChanged = True: Exit Property
    Next
End Property

' The compiler begins to work on the texts as they are now: all of them are open from here on, so that it is known what the program has of each.
Public Sub Hold()
    Dim d As ModuleDoc
    For Each d In Project.Docs
        If d.OpenText() = "" Then d.Buffer.Hold
    Next
    NotePlaces Project
End Sub

' It is done: the program has those texts, whatever was changed meanwhile.
Public Sub KeepHeld()
    Dim d As ModuleDoc
    For Each d In Project.Docs
        If Not d.Buffer Is Nothing Then d.Buffer.KeepHeld
    Next
    Declares = ""
    If DeclaresFile <> "" Then If FileExists(DeclaresFile) Then Declares = ReadTextFile(DeclaresFile)
End Sub

Public Sub PutBack()
    Dim d As ModuleDoc
    For Each d In Project.Docs
        If Not d.Buffer Is Nothing Then d.Buffer.PutKeptBack
    Next
End Sub

' How the lines of the changed modules moved, for the compiler's -moved.
Public Property Get Moves() As String
    Dim d As ModuleDoc, s As String
    For Each d In Project.Docs
        If Not d.Buffer Is Nothing Then
            s = d.Buffer.Moves()
            If s <> "" Then Moves = Moves & d.PlaceForCompiler & vbTab & s & vbLf
        End If
    Next
    ' (also when no line has moved it must be said: the compiler cannot know it, and refuses a procedure that is running)
    If Moves = "" Then Moves = vbLf
End Property
