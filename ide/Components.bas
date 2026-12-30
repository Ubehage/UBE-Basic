Attribute VB_Name = "Components"
' The DLLs and libraries of controls of the group that a project uses (ide/DESIGN.md "The components of the group").
Option Explicit

' A DLL or library of controls: the name of its file as programs know it, on Linux too ("Parts.dll"). "": it is neither.
Public Function ComponentFile(ByVal Project As ProjectDoc) As String
    Dim e As String, s As String
    Select Case LCase$(Project.Setting("Type"))
    Case "oledll": e = ".dll"
    Case "control": e = ".ocx"
    Case Else: Exit Function
    End Select
    s = BareName(Project.Setting("ExeName32"))
    If s = "" Then s = Project.Name
    ComponentFile = s & e
End Function

' The file's name in Path without its folder and ending.
Private Function BareName(ByVal Path As String) As String
    Path = Replace(Path, "/", "\")
    BareName = Mid$(Path, InStrRev(Path, "\") + 1)
    If InStrRev(BareName, ".") > 1 Then BareName = Left$(BareName, InStrRev(BareName, ".") - 1)
End Function

' The components of the group that Project uses, each after those that it uses itself.
Public Function ComponentsOf(ByVal Project As ProjectDoc) As Collection
    Set ComponentsOf = New Collection
    AddUsed Project, ComponentsOf, "|" & ObjPtr(Project) & "|"
End Function

' (Seen: the projects that are being looked at: two may use each other)
Private Sub AddUsed(ByVal Project As ProjectDoc, ByVal List As Collection, ByVal Seen As String)
    Dim q As ProjectDoc, p As ProjectDoc
    For Each q In Work.Projects
        If ComponentFile(q) <> "" And InStr(Seen, "|" & ObjPtr(q) & "|") = 0 Then
            For Each p In List
                If p Is q Then Exit For
            Next
            If p Is Nothing Then
                If Uses(Project, q) Then
                    AddUsed q, List, Seen & ObjPtr(q) & "|"
                    List.Add q
                End If
            End If
        End If
    Next
End Sub

' Project names the component Other: with a Reference= or Object= line, or as text for CreateObject.
Private Function Uses(ByVal Project As ProjectDoc, ByVal Other As ProjectDoc) As Boolean
    Dim rows() As String, k As Long, s As String, w() As String, known As String, d As ModuleDoc, look As String
    known = LCase$(BareName(ComponentFile(Other)))
    rows = Split(Project.Values("reference") & Project.Values("object"), vbLf)
    For k = 0 To UBound(rows)
        s = Trim$(rows(k))
        If Left$(s, 3) = "*\A" Then
            If SamePlace(FullPath(Project.Folder, Trim$(Split(Mid$(s, 4) & ";", ";")(0))), Other.PlaceForCompiler) Then Uses = True: Exit Function
        ElseIf s <> "" Then
            If InStr(s, ";") > 0 Then
                s = Trim$(Mid$(s, InStrRev(s, ";") + 1))
            Else
                w = Split(s & "####", "#")
                s = w(3)
            End If
            If LCase$(BareName(s)) = known Then Uses = True: Exit Function
        End If
    Next
    look = """" & Other.Name & "."
    For Each d In Project.Docs
        If d.OpenText() = "" Then
            For k = 0 To d.Buffer.Count - 1
                If InStr(1, d.Buffer.Item(k), look, vbTextCompare) > 0 Then Uses = True: Exit Function
            Next
        End If
    Next
End Function

Public Function SamePlace(ByVal A As String, ByVal B As String) As Boolean
    If PathSeparator() = "\" Then SamePlace = (LCase$(A) = LCase$(B)) Else SamePlace = (A = B)
End Function

' A project's lines and texts as they are now, with the ages of the other files that it is made from.
Public Function MadeFrom(ByVal Project As ProjectDoc) As String
    Dim d As ModuleDoc, w As Variant, s As String
    s = Project.PlaceForCompiler & vbLf & Project.FileText()
    For Each w In Array("ResFile32", "CompatibleEXE32", "HelpFile")
        If Project.Setting(CStr(w)) <> "" Then s = s & AgeOf(FullPath(Project.Folder, Project.Setting(CStr(w))))
    Next
    ' (components that are not of the group)
    For Each w In Split(Project.Values("reference"), vbLf)
        If UBound(Split(w, "#")) >= 3 Then s = s & AgeOf(FullPath(Project.Folder, Split(w, "#")(3)))
    Next
    For Each w In Split(Project.Values("object"), vbLf)
        If InStr(w, ";") > 0 Then s = s & AgeOf(FullPath(Project.Folder, Trim$(Mid$(w, InStrRev(w, ";") + 1))))
    Next
    For Each d In Project.Docs
        s = s & vbLf & d.PlaceForCompiler & AgeOf(d.Path) & AgeOf(d.BinaryPath) & vbLf
        If d.OpenText() = "" Then s = s & d.PiecesNo & vbLf & d.FileText()
    Next
    MadeFrom = s
End Function

Private Function AgeOf(ByVal Path As String) As String
    AgeOf = "|" & Path
    On Error Resume Next
    If FileExists(Path) Then AgeOf = AgeOf & "|" & FileLen(Path) & "|" & CDbl(FileDateTime(Path))
End Function
