Attribute VB_Name = "HostBook"
' The ActiveX controls that a project names in its Object lines, for the toolbox.
Option Explicit

Private mLine() As String            ' the values of the Object lines that were looked at,
Private mTools() As String           ' and the controls in each: "Library.Class|..."
Private mCount As Long

' "Library.Class|..." of all of them.
Public Function HostTools(ByVal Project As ProjectDoc) As String
    Dim w() As String, k As Long
    w = Split(Project.Values("Object"), vbLf)
    For k = 0 To UBound(w)
        If w(k) <> "" Then HostTools = HostTools & ToolsOf(Project, w(k))
    Next
    If HostTools <> "" Then HostTools = Left$(HostTools, Len(HostTools) - 1)
End Function

Private Function ToolsOf(ByVal Project As ProjectDoc, ByVal Line As String) As String
    Dim k As Long, t As ComTypes
    For k = 0 To mCount - 1
        If mLine(k) = Project.Folder & "|" & Line Then ToolsOf = mTools(k): Exit Function
    Next
    On Error Resume Next
    Set t = New ComTypes
    t.Folder = Project.Folder
    t.ForLinux = (PathSeparator() = "/")
    t.AddHost Line, ""
    ToolsOf = t.HostClasses()
    On Error GoTo 0
    ReDim Preserve mLine(0 To mCount): ReDim Preserve mTools(0 To mCount)
    mLine(mCount) = Project.Folder & "|" & Line: mTools(mCount) = ToolsOf
    mCount = mCount + 1
End Function

' The tools for Doc's designer: "Project1.Meter|..." the project's own controls. Those that use Doc themselves cannot stand on it.
Public Function OwnTools(ByVal Doc As ModuleDoc) As String
    Dim d As ModuleDoc
    For Each d In Doc.Project.Docs
        If d.Kind = "usercontrol" Then
            If Not StandsOn(Doc, d, "|") Then OwnTools = OwnTools & "|" & Doc.Project.Name & "." & d.Name
        End If
    Next
    OwnTools = Mid$(OwnTools, 2)
End Function

' Is Part the control Whole, or does it stand somewhere on it?
Private Function StandsOn(ByVal Part As ModuleDoc, ByVal Whole As ModuleDoc, ByVal Seen As String) As Boolean
    Dim d As ModuleDoc
    If Part Is Whole Then StandsOn = True: Exit Function
    If InStr(Seen, "|" & LCase$(Whole.Name) & "|") > 0 Then Exit Function
    If Whole.OpenText() <> "" Then Exit Function
    For Each d In Whole.Project.Docs
        If d.Kind = "usercontrol" And Not d Is Whole Then
            If InStr(1, Whole.Buffer.Head, "Begin " & Whole.Project.Name & "." & d.Name & " ", vbTextCompare) > 0 Then
                If StandsOn(Part, d, Seen & LCase$(Whole.Name) & "|") Then StandsOn = True: Exit Function
            End If
        End If
    Next
End Function

' The ToolboxBitmap of a UserControl as colours, 16 in a row, 15 rows, -1 where nothing is to be seen (the colour of the lower left corner, as
' in every toolbox); an empty text: it has none.
Public Function ToolColors(ByVal Doc As ModuleDoc, ByVal Pad As Object) As String
    Dim v As String, p As StdPicture, x As Long, y As Long, none As Long, c As Long, w() As String
    If Doc.OpenText() <> "" Then Exit Function
    If InStr(Doc.Buffer.Head, "ToolboxBitmap") = 0 Then Exit Function
    If Doc.OpenDesign() <> "" Then Exit Function
    v = Doc.Design.Bin.PictureIn(Doc.Design.Root.Value("ToolboxBitmap"))
    If v = "" Then Exit Function
    Set p = PictureFrom(v)
    If p Is Nothing Then Exit Function
    On Error GoTo None
    Pad.PaintPicture p, 0, 0, 16, 15
    none = Pad.Point(0, 14)
    ReDim w(0 To 239)
    For y = 0 To 14
        For x = 0 To 15
            c = Pad.Point(x, y)
            w(y * 16 + x) = IIf(c = none, "-1", CStr(c))
        Next
    Next
    ToolColors = Join(w, ",")
None:
End Function

' The picture of a file's bytes, a letter for each; Nothing: it cannot be read.
Public Function PictureFrom(ByVal Bytes As String) As StdPicture
    Dim b() As Byte, k As Long, f As String
    ReDim b(0 To Len(Bytes))
    For k = 1 To Len(Bytes): b(k - 1) = AscW(Mid$(Bytes, k, 1)): Next
    On Error GoTo None
    f = JoinPath(StateFolder(), "picture-" & ProcessId() & ".tmp")
    WriteBytesFile f, b, Len(Bytes)
    Set PictureFrom = LoadPicture(f)
None:
    On Error Resume Next
    If f <> "" Then Kill f
End Function

' The line at the top of a form that uses the control Class of a library; "" for another control.
Public Function HostLine(ByVal Project As ProjectDoc, ByVal Class As String) As String
    Dim w() As String, k As Long, p As Long
    w = Split(Project.Values("Object"), vbLf)
    For k = 0 To UBound(w)
        If w(k) <> "" Then
            If InStr("|" & ToolsOf(Project, w(k)), "|" & Class & "|") > 0 Then
                p = InStr(w(k), ";")
                HostLine = "Object = """ & Trim$(Left$(w(k), p - 1)) & """; """ & Trim$(Mid$(w(k), p + 1)) & """"
                Exit Function
            End If
        End If
    Next
End Function
