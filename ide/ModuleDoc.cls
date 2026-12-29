VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ModuleDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A module in the IDE: its file and, once it was looked at, its text.
Option Explicit

Public Kind As String               ' the key of its line in the project file, in small letters
Public Name As String
Public FromLibrary As Boolean        ' opened from the library that a project uses: std-lib, or the copy that its Library= names
Public Path As String
Public Written As String            ' the path as the project file has it
Public Project As ProjectDoc
Public IsNew As Boolean             ' it has no file yet
Public WithEvents Buffer As TextBuffer
' where its editor was
Public CaretL As Long
Public CaretC As Long
Public TopLine As Long

Public Property Get KindShown() As String
    Select Case Kind
    Case "module": KindShown = "Module"
    Case "class": KindShown = "Class"
    Case "form": KindShown = "Form"
    Case "usercontrol": KindShown = "UserControl"
    Case "propertypage": KindShown = "PropertyPage"
    Case Else: KindShown = "UserDocument"
    End Select
End Property

' A file of the standard library that is looked at from another project: it is never changed there (ide/DESIGN.md "The library").
Public Property Get IsLibrary() As Boolean
    Dim root As String
    If FromLibrary Then IsLibrary = True: Exit Property
    root = LCase$(LibraryFolder()) & PathSeparator()
    If root = PathSeparator() Then Exit Property
    If LCase$(Left$(Path, Len(root))) <> root Then Exit Property
    IsLibrary = True
    If Not Project Is Nothing Then IsLibrary = (LCase$(Left$(Project.Path, Len(root))) <> root)
End Property

' The path as the compiler makes it of the line in the project file.
Public Property Get PlaceForCompiler() As String
    Dim w As String
    If Project Is Nothing Then PlaceForCompiler = Path: Exit Property
    w = Written
    If PathSeparator() = "/" Then w = Replace(w, "\", "/")
    If Mid$(w, 2, 1) = ":" Or Left$(w, 1) = "\" Or Left$(w, 1) = "/" Then PlaceForCompiler = w Else PlaceForCompiler = FolderPart(Project.PlaceForCompiler) & PathSeparator() & w
End Property

' "" or why it cannot be read.
Public Function OpenText() As String
    Dim enc As Long, text As String
    If Not Buffer Is Nothing Then Exit Function
    On Error GoTo Failed
    text = LoadText(Path, enc)
    TakeText text, enc
    Exit Function
Failed:
    OpenText = Path & ": " & Err.Description
End Function

Public Sub TakeText(ByVal Text As String, ByVal Encoding As Long)
    Dim n As Long, lines As Long
    n = HeadSize(Text, lines)
    If Buffer Is Nothing Then Set Buffer = New TextBuffer
    Buffer.Head = Left$(Text, n)
    Buffer.HeadLines = lines
    Buffer.Encoding = Encoding
    Buffer.Take Mid$(Text, n + 1)
    ' (a file of one line or none)
    If Buffer.Count = 1 And lines > 0 And InStr(Buffer.Head, vbCrLf) = 0 Then Buffer.LineEnd = vbLf
End Sub

Public Function FileText() As String
    FileText = Buffer.Head & Buffer.Whole()
End Function

Public Property Get Dirty() As Boolean
    If IsNew Then Dirty = True: Exit Property
    If Not Buffer Is Nothing Then Dirty = Buffer.Dirty
End Property

Public Function Save() As String
    Dim enc As Long, n As Long, k As Long
    n = Buffer.Count - 1: k = Len(Buffer.Item(n))
    If Dirty And k > 0 Then Buffer.Change n, k, n, k, vbCrLf                         ' (as VB6: a file ends with a line end)
    enc = Buffer.Encoding
    Save = SaveText(Path, FileText(), enc)
    If Save = "" Then Buffer.Encoding = enc: Buffer.Saved: IsNew = False
End Function

' Another name for the module: the line Attribute VB_Name (and, of a form, the line Begin) says it.
Public Sub Rename(ByVal NewName As String)
    Dim h As String, p As Long, e As Long, problem As String
    problem = OpenText()
    If problem <> "" Then Err.Raise 75, , problem
    h = Buffer.Head
    p = InStr(1, h, "Attribute VB_Name = """, vbTextCompare)
    If p > 0 Then
        p = p + 21
        e = InStr(p, h, """")
        h = Left$(h, p - 1) & NewName & Mid$(h, e)
    ElseIf Kind = "module" Then
        h = "Attribute VB_Name = """ & NewName & """" & Buffer.LineEnd & h
        Buffer.HeadLines = Buffer.HeadLines + 1
    End If
    If Kind <> "module" And Kind <> "class" Then
        p = InStr(1, h, "Begin VB.", vbTextCompare)
        If p > 0 Then
            p = InStr(p, h, " " & Name, vbTextCompare)
            If p > 0 Then h = Left$(h, p) & NewName & Mid$(h, p + 1 + Len(Name))
        End If
    End If
    Buffer.Head = h
    Buffer.NeverSaved
End Sub
