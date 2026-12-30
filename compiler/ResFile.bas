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
    If Proj.VisualStyles Then
        If Not List.HasManifest(False) Then AddManifest List, IIf(Proj.Component And Not Proj.OutOfProcess, 2, 1)
    End If
    If Proj.HasVersion Then
        MakeVersion v, Proj, ExeName
        List.Add 16, 1, 1033, v.B, v.Count
    End If
End Sub

' What makes Windows give the program its controls of today: number 1 in a program, 2 in a library.
Private Sub AddManifest(ByVal List As ResourceList, ByVal Number As Long)
    Dim s As String, b() As Byte, i As Long
    s = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><assembly xmlns=""urn:schemas-microsoft-com:asm.v1"" manifestVersion=""1.0""><dependency><dependentAssembly>" & _
        "<assemblyIdentity type=""win32"" name=""Microsoft.Windows.Common-Controls"" version=""6.0.0.0"" processorArchitecture=""*"" publicKeyToken=""6595b64144ccf1df"" language=""*""/>" & _
        "</dependentAssembly></dependency></assembly>"
    ReDim b(0 To Len(s))
    For i = 1 To Len(s)
        b(i - 1) = Asc(Mid$(s, i, 1))
    Next
    List.Add 24, Number, 1033, b, Len(s)
End Sub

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
