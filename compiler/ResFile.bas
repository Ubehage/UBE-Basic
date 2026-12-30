Attribute VB_Name = "ResFile"
' The resources the compiler makes itself: the version of the project (vb6-lang/24-app-and-globals.md "App.Major,
' Minor, Revision and the version texts"), as VB6 writes it, and its icon.
Option Explicit

Private Type ByteList
    B() As Byte
    Count As Long
End Type

' The bitmap that a UserControl has for the toolbox of a designer becomes the bitmap Number: False when it has none.
Public Function AddToolBitmap(ByVal List As ResourceList, ByVal Form As FormFile, ByVal Number As Long) As Boolean
    Dim b() As Byte, i As Long, n As Long, start As Long
    If Form.ToolData < 0 Then Exit Function
    start = Form.DataStart(Form.ToolData)
    n = Form.DataStart(Form.ToolData + 1) - start - 14              ' (without the header of a bitmap file)
    If n < 40 Then Exit Function
    If Form.DataByte(start) <> 66 Or Form.DataByte(start + 1) <> 77 Then Exit Function
    ReDim b(0 To n - 1)
    For i = 0 To n - 1
        b(i) = Form.DataByte(start + 14 + i)
    Next
    List.Add 2, Number, 1033, b, n
    AddToolBitmap = True
End Function

' Adds to List the version data of project Proj, when it has any, and the program's icon: the SetSize bytes of the icon file SetIcon, else
' that of form IconOf, or else, when IconPath is not "", the one in that file; ExeName is the program's file name.
Public Sub AddOwnResources(ByVal List As ResourceList, ByVal Proj As ProjectFile, ByVal ExeName As String, ByVal IconOf As FormFile, ByVal IconPath As String, _
    ByRef SetIcon() As Byte, ByVal SetSize As Long)
    Dim v As ByteList, b() As Byte, i As Long, n As Long, start As Long
    If SetSize > 0 Then
        AddIcon List, SetIcon, SetSize
    ElseIf Not IconOf Is Nothing Then
        start = IconOf.DataStart(IconOf.IconData)
        n = IconOf.DataStart(IconOf.IconData + 1) - start
        ReDim b(0 To n)
        For i = 0 To n - 1
            b(i) = IconOf.DataByte(start + i)
        Next
    ElseIf IconPath <> "" Then
        n = ReadBytesFile(IconPath, b)
    End If
    If n > 0 Then AddIcon List, b, n
    AddManifest List, Proj
    If Proj.HasVersion Then
        MakeVersion v, Proj, ExeName
        List.Add 16, 1, 1033, v.B, v.Count
    End If
End Sub

' The program's manifest, number 1 in a program and 2 in a library: that of the .res file, else the file that the project names, else one from the
' project's lines (compiler/DESIGN.md "The manifest").
Private Sub AddManifest(ByVal List As ResourceList, ByVal Proj As ProjectFile)
    Dim s As String, b() As Byte, i As Long, n As Long, library As Boolean
    library = Proj.Component And Not Proj.OutOfProcess
    If List.HasManifest(False) Or LCase$(Proj.ManifestPath) = "none" Then Exit Sub
    If Proj.ManifestPath <> "" Then
        n = ReadBytesFile(Proj.ManifestPath, b)
    Else
        ' a library has the look of the program that uses it, unless its project asks
        If library And Not (Proj.StylesAsked And Proj.VisualStyles) Then Exit Sub
        s = ManifestText(Proj, library)
        n = Len(s)
        ReDim b(0 To n)
        For i = 1 To n
            b(i - 1) = Asc(Mid$(s, i, 1))
        Next
    End If
    If n > 0 Then List.Add 24, IIf(library, 2, 1), 1033, b, n
End Sub

Private Function ManifestText(ByVal Proj As ProjectFile, ByVal IsLibrary As Boolean) As String
    Dim s As String, w As String, level As String, k As Long, ids() As String
    s = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & vbCrLf & "<assembly xmlns=""urn:schemas-microsoft-com:asm.v1"" manifestVersion=""1.0"">" & vbCrLf
    If Proj.VisualStyles Then
        s = s & "<dependency><dependentAssembly><assemblyIdentity type=""win32"" name=""Microsoft.Windows.Common-Controls"" version=""6.0.0.0"" processorArchitecture=""*"" " & _
            "publicKeyToken=""6595b64144ccf1df"" language=""*""/></dependentAssembly></dependency>" & vbCrLf
    End If
    If Not IsLibrary Then
        level = Proj.ManifestSetting("executionlevel")
        If level = "" Then level = "asInvoker"
        s = s & "<trustInfo xmlns=""urn:schemas-microsoft-com:asm.v3""><security><requestedPrivileges><requestedExecutionLevel level=""" & level & """ uiAccess=""" & _
            IIf(Proj.ManifestSetting("uiaccess") = "", "false", "true") & """/></requestedPrivileges></security></trustInfo>" & vbCrLf
        ' Windows 7, 8, 8.1, and 10 with 11
        s = s & "<compatibility xmlns=""urn:schemas-microsoft-com:compatibility.v1""><application>"
        ids = Split("35138b9a-5d96-4fbd-8e2d-a2440225f93a 4a2f28e3-53b9-4441-ba9c-d69d4a4a6e38 1f676c76-80e1-4239-95bb-83d0f6d0da78 8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a", " ")
        For k = 0 To UBound(ids)
            s = s & "<supportedOS Id=""{" & ids(k) & "}""/>"
        Next
        s = s & "</application></compatibility>" & vbCrLf
        Select Case Proj.ManifestSetting("dpiawareness")
        Case "unaware": w = Element("dpiAware", "2005", "false") & Element("dpiAwareness", "2016", "unaware")
        Case "system": w = Element("dpiAware", "2005", "true") & Element("dpiAwareness", "2016", "system")
        Case "perMonitor": w = Element("dpiAware", "2005", "true/pm") & Element("dpiAwareness", "2016", "PerMonitor")
        Case "perMonitorV2": w = Element("dpiAware", "2005", "true/pm") & Element("dpiAwareness", "2016", "PerMonitorV2, PerMonitor")
        End Select
        w = w & Element("gdiScaling", "2017", Proj.ManifestSetting("gdiscaling")) & Element("longPathAware", "2016", Proj.ManifestSetting("longpathaware")) & _
            Element("activeCodePage", "2019", Proj.ManifestSetting("activecodepage")) & Element("heapType", "2020", Proj.ManifestSetting("heaptype")) & _
            Element("highResolutionScrollingAware", "2013", Proj.ManifestSetting("highresolutionscrolling")) & _
            Element("ultraHighResolutionScrollingAware", "2013", Proj.ManifestSetting("highresolutionscrolling")) & _
            Element("printerDriverIsolation", "2011", Proj.ManifestSetting("printerdriverisolation")) & _
            Element("disableWindowFiltering", "2011", Proj.ManifestSetting("disablewindowfiltering"))
        If w <> "" Then s = s & "<application xmlns=""urn:schemas-microsoft-com:asm.v3""><windowsSettings>" & w & "</windowsSettings></application>" & vbCrLf
    End If
    ManifestText = s & "</assembly>" & vbCrLf
End Function

' One of Windows' settings; Year is that of its schema. "" when there is no value.
Private Function Element(ByVal Name As String, ByVal Year As String, ByVal Value As String) As String
    If Value <> "" Then Element = "<" & Name & " xmlns=""http://schemas.microsoft.com/SMI/" & Year & "/WindowsSettings"">" & Value & "</" & Name & ">"
End Function

' The images of the icon file File, of K bytes (type 3, names 30001, 30002 ...), and the list of them (type 14, name 1), with the
' numbers and the language that VB6 gives them: files of resources number their own images from 1.
Private Sub AddIcon(ByVal Res As ResourceList, ByRef File() As Byte, ByVal K As Long)
    Dim count As Long, i As Long, e As Long, size As Long, at As Long, list As ByteList, one As ByteList
    If k < 22 Then Exit Sub
    If File(2) <> 1 Then Exit Sub
    count = File(4)
    ReDim list.B(0 To 1023)
    AddWord list, 0
    AddWord list, 1
    AddWord list, count
    For i = 0 To count - 1
        e = 6 + i * 16
        If 22 + i * 16 > k Then Exit Sub
        size = NumberAt(File, e + 8)
        at = NumberAt(File, e + 12)
        If size < 1 Or at < 1 Or size > k Or at > k - size Then Exit Sub
        ReDim one.B(0 To size)
        one.Count = 0
        For at = at To at + size - 1
            AddByte one, File(at)
        Next
        Res.Add 3, 30001 + i, 0, one.B, one.Count
        For at = e To e + 11
            AddByte list, File(at)
        Next
        AddWord list, 30001 + i
    Next
    Res.Add 14, 1, 0, list.B, list.Count
End Sub

Private Function NumberAt(ByRef File() As Byte, ByVal At As Long) As Long
    If File(At + 3) > 127 Then Exit Function
    NumberAt = File(At) + File(At + 1) * 256& + File(At + 2) * 65536 + File(At + 3) * 16777216
End Function

Private Sub MakeVersion(ByRef V As ByteList, ByVal Proj As ProjectFile, ByVal ExeName As String)
    Dim i As Long, ver As String, a As Long, s As Long, t As Long
    ReDim V.B(0 To 1023)
    ver = CStr(Proj.Major) & "." & Padded(Proj.Minor, 2)
    If Proj.Revision > 0 Then ver = ver & "." & Padded(Proj.Revision, 4)
    ' VS_VERSIONINFO: every block is its length, the length of its value, 1 for text, its name and its value
    a = OpenBlock(v, "VS_VERSION_INFO", 52, 0)
    AddLong v, &HFEEF04BD
    AddLong v, &H10000
    For i = 1 To 2                       ' the file's and the product's version: Major.Minor.0.Revision
        AddWord v, Proj.Minor
        AddWord v, Proj.Major
        AddWord v, Proj.Revision
        AddWord v, 0
    Next
    AddLong v, 0
    AddLong v, 0
    AddLong v, 4                         ' VOS__WINDOWS32
    AddLong v, 1                         ' VFT_APP
    For i = 1 To 3
        AddLong v, 0
    Next
    s = OpenBlock(v, "VarFileInfo", 0, 0)
    t = OpenBlock(v, "Translation", 4, 0)
    AddWord v, &H409
    AddWord v, 1200
    CloseBlock v, t
    CloseBlock v, s
    s = OpenBlock(v, "StringFileInfo", 0, 1)
    t = OpenBlock(v, "040904B0", 0, 1)
    AddText v, "Comments", Proj.Comments
    AddText v, "CompanyName", Proj.CompanyName
    AddText v, "FileDescription", Proj.FileDescription
    AddText v, "LegalCopyright", Proj.LegalCopyright
    AddText v, "LegalTrademarks", Proj.LegalTrademarks
    AddText v, "ProductName", IIf(Proj.ProductName <> "", Proj.ProductName, IIf(Proj.Title <> "", Proj.Title, Proj.Name))
    AddText v, "FileVersion", ver
    AddText v, "ProductVersion", ver
    AddText v, "InternalName", Proj.Name
    AddText v, "OriginalFilename", ExeName
    CloseBlock v, t
    CloseBlock v, s
    CloseBlock v, a
End Sub

' Value with zeros before it, at least Digits long.
Private Function Padded(ByVal Value As Long, ByVal Digits As Long) As String
    Padded = CStr(Value)
    Do While Len(Padded) < Digits
        Padded = "0" & Padded
    Loop
End Function

Private Sub AddByte(ByRef L As ByteList, ByVal Value As Long)
    If L.Count > UBound(L.B) Then ReDim Preserve L.B(0 To L.Count * 2 + 1)
    L.B(L.Count) = Value
    L.Count = L.Count + 1
End Sub

Private Sub AddWord(ByRef L As ByteList, ByVal Value As Long)
    AddByte L, Value And 255
    AddByte L, (Value \ 256) And 255
End Sub

Private Sub AddLong(ByRef L As ByteList, ByVal Value As Long)
    AddWord L, Value And &HFFFF&
    AddWord L, ((Value And &HFFFF0000) \ 65536) And &HFFFF&
End Sub

' The units of a text and a zero.
Private Sub AddUnits(ByRef L As ByteList, ByVal Text As String)
    Dim k As Long
    For k = 1 To Len(Text)
        AddWord L, AscW(Mid$(Text, k, 1)) And &HFFFF&
    Next
    AddWord L, 0
End Sub

Private Sub AlignFour(ByRef L As ByteList)
    Do While (L.Count And 3) <> 0
        AddByte L, 0
    Loop
End Sub

' Starts a block with a value of ValueSize bytes that the caller writes; gives its place for CloseBlock.
Private Function OpenBlock(ByRef L As ByteList, ByVal Name As String, ByVal ValueSize As Long, ByVal IsText As Long) As Long
    AlignFour L
    OpenBlock = L.Count
    AddWord L, 0
    AddWord L, ValueSize
    AddWord L, IsText
    AddUnits L, Name
    AlignFour L
End Function

Private Sub CloseBlock(ByRef L As ByteList, ByVal Start As Long)
    L.B(Start) = (L.Count - Start) And 255
    L.B(Start + 1) = ((L.Count - Start) \ 256) And 255
End Sub

' A text of the version, left out when it is empty (as VB6). Its size is given in characters, with the zero.
Private Sub AddText(ByRef L As ByteList, ByVal Name As String, ByVal Value As String)
    Dim b As Long
    If Value = "" Then Exit Sub
    b = OpenBlock(L, Name, Len(Value) + 1, 1)
    AddUnits L, Value
    CloseBlock L, b
End Sub
