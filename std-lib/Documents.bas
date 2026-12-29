Attribute VB_Name = "Documents"
' The files of UserDocuments (.vbd) and how one goes to another (compiler/DESIGN.md "User documents").
Option Explicit

Public PerThread GoingFrom As LongLong     ' DocumentFrame.Travel makes a document: the window that it comes into, and its file
Public PerThread GoingFor As String

Private Const HEADER As String = "UBE document 1"          ' the first characters; then the document's name, and the bytes of a PropertyBag

' Where the document Name keeps its properties when nobody says otherwise: beside the program.
Public Function FileOfDocument(ByVal Name As String) As String
    FileOfDocument = InFolder(Name & ".vbd")
End Function

Private Function InFolder(ByVal File As String) As String
    Dim s As String
    s = App.Path
    If Right$(s, 1) <> PathMark() Then s = s & PathMark()
    InFolder = s & File
End Function

Private Function PathMark() As String
#If Win32 Then
    PathMark = "\"
#Else
    PathMark = "/"
#End If
End Function

' The window's title for it: its name, or that of its own file.
Public Function TitleOfDocument(ByVal Document As UserDocument) As String
    TitleOfDocument = TypeName(Document)
    If StrComp(Document.FileName, FileOfDocument(TitleOfDocument), vbTextCompare) = 0 Then Exit Function
    TitleOfDocument = LastPart(Document.FileName)
    If LCase$(Right$(TitleOfDocument, 4)) = ".vbd" Then TitleOfDocument = Left$(TitleOfDocument, Len(TitleOfDocument) - 4)
End Function

Private Function LastPart(ByVal Path As String) As String
    Dim k As Long
    k = InStrRev(Path, "/")
    If PathMark() = "\" Then If InStrRev(Path, "\") > k Then k = InStrRev(Path, "\")
    LastPart = Mid$(Path, k + 1)
End Function

' What NavigateTo's Target may mean: the document Name (small letters) with the file File. Target is a name, with or without .vbd, or the path of a
' .vbd file, which says itself what document it is of.
Public Function FindDocument(ByVal Target As String, ByRef Name As String, ByRef File As String) As Boolean
    Dim isFile As Boolean
    If LCase$(Left$(Target, 8)) = "file:///" Then Target = Mid$(Target, IIf(PathMark() = "\", 9, 8))
    If PathMark() = "\" Then Target = Replace(Target, "/", "\") Else Target = Replace(Target, "\", "/")
    Name = LastPart(Target)
    isFile = LCase$(Right$(Name, 4)) = ".vbd"
    If Name = "" Or (Not isFile And Name <> Target) Then Exit Function
    If Not isFile And Name Like "*[:*?<>|""]*" Then Exit Function                       ' (mailto: and the like)
    If isFile Then File = Target Else File = Target & ".vbd"
    If Left$(File, 1) <> PathMark() And Mid$(File, 2, 1) <> ":" Then File = InFolder(File)
    If isFile Then Name = Left$(Name, Len(Name) - 4)
    ReadDocumentFile File, Name
    Name = LCase$(Name)
    FindDocument = True
End Function

' The properties in the file, and the document that it is of; Nothing when there is no such file, or another program made it.
Public Function ReadDocumentFile(ByVal File As String, ByRef Name As String) As PropertyBag
    Dim b() As Byte, c() As Byte, s As String, n As Long, k As Long
    If Dir$(File, vbHidden Or vbSystem Or vbReadOnly) = "" Then Exit Function
    ReadWhole File, b
    n = UBound(b) + 1
    s = b
    If Left$(s, Len(HEADER) + 1) <> HEADER & vbLf Then Exit Function
    k = InStr(Len(HEADER) + 2, s, vbLf)
    If k = 0 Then Exit Function
    Name = Mid$(s, Len(HEADER) + 2, k - Len(HEADER) - 2)
    Set ReadDocumentFile = New PropertyBag
    If n <= 2 * k Then Exit Function
    ReDim c(0 To n - 2 * k - 1)
    MemCopy VarPtr(c(0)), VarPtr(b(0)) + 2 * k, n - 2 * k
    ReadDocumentFile.Contents = c
End Function

' Returns "", or why not. The old file stays until the new one is whole.
Public Function WriteDocumentFile(ByVal File As String, ByVal Document As String, ByVal Bag As PropertyBag) As String
    Dim b() As Byte, c() As Byte, n As Long, was As Boolean, old As String
    was = Dir$(File, vbHidden Or vbSystem Or vbReadOnly) <> ""
    If was Then
        If ReadDocumentFile(File, old) Is Nothing Then
            WriteDocumentFile = Document & " was not saved: " & File & " was made by another program (VB6, for example), and is left as it is."
            Exit Function
        End If
    End If
    b = HEADER & vbLf & Document & vbLf
    n = UBound(b) + 1
    c = Bag.Contents
    If UBound(c) >= 0 Then
        ReDim Preserve b(0 To n + UBound(c))
        MemCopy VarPtr(b(0)) + n, VarPtr(c(0)), UBound(c) + 1
    End If
    On Error GoTo failed
    WriteWhole File & ".new", b
    If was Then Kill File
    Name File & ".new" As File
    Exit Function
failed:
    WriteDocumentFile = Document & " was not saved in " & File & ": " & Err.Description
End Function
