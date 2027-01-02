VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ComTypes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The type libraries of a project's Reference= lines (compiler/DESIGN.md "References"). For every type of them that the program
' names a class module is written here, in UBE: its members call the object's own functions. Constants, Types and functions of DLLs of
' one library come into one standard module. Only what the program names, by any of its identifiers, is written, and what that needs.
Option Explicit

Private Const FLAG_RESTRICTED As Long = 1          ' of a function
Private Const FLAG_APPOBJECT As Long = 1           ' its members can be used without an object
Private Const FLAG_PREDECLARED As Long = 8         ' its name is also an object
Private Const FLAG_CREATE As Long = 2              ' of a class: New may make it
Private Const FLAG_CONTROL As Long = 32            ' of a class: it is an ActiveX control
' What a form adds to every control: a control's own members of these names are reached through its property Object (as VB6).
Private Const EXTENDER_NAMES As String = "|object|parent|container|index|left|top|width|height|move|visible|tabindex|tabstop|causesvalidation" & _
    "|tooltiptext|whatsthishelpid|showwhatsthis|helpcontextid|dragmode|dragicon|drag|setfocus|zorder|name|tag|"
Private Const EXTENDER_EVENTS As String = "|gotfocus|lostfocus|validate|dragdrop|dragover|objectevent|"
Private Const IN_PARAM As Long = 1
Private Const OUT_PARAM As Long = 2
Private Const LCID_PARAM As Long = 4
Private Const OPT_PARAM As Long = 16
Private Const IDISPATCH_ID As String = "00020400-0000-0000-C000-000000000046"
Private Const IUNKNOWN_ID As String = "00000000-0000-0000-C000-000000000046"
Private Const STDOLE_ID As String = "00020430-0000-0000-C000-000000000046"
Private Const STDFMT_ID As String = "6B263850-900B-11D0-9484-00A0C91110ED"          ' MSSTDFMT.DLL: StdDataFormat
Private Const BIND_ID As String = "56BF9020-7A2F-11D0-9482-00A0C91110ED"            ' MSBIND.DLL: BindingCollection
Private Const SOME_OBJECT As Long = -2
Private Const CELLS As Long = 10                   ' the LongLongs that one converted argument takes (std-lib's SysCom.ComArg)

' What a value is for UBE (MapDesc)
Private Const MK_NONE As Long = 0                  ' it cannot be used
Private Const MK_NUMBER As Long = 1                ' a whole number, a Boolean, an address
Private Const MK_FLOAT As Long = 2
Private Const MK_CURRENCY As Long = 3
Private Const MK_TEXT As Long = 4                  ' a BSTR
Private Const MK_VARIANT As Long = 5
Private Const MK_OBJECT As Long = 6
Private Const MK_ARRAY As Long = 7
Private Const MK_RECORD As Long = 8
Private Const MK_WIDE As Long = 9                  ' the address of a text in UTF-16
Private Const MK_NARROW As Long = 10               ' the same in the ANSI code page
Private Const MK_DECIMAL As Long = 11

Private Const RK_NONE As Long = 1                  ' kinds of records: one that UBE has no form for,
Private Const RK_PLAIN As Long = 2                 ' one that a Type holds as it is, one with members of another form
Private Const RK_RICH As Long = 3

Private Type Mapped
    Kind As Long
    Level As Long                                  ' 0: the value itself, 1: its address
    Text As String                                 ' the type in UBE
    Vt As Long
    Size As Long                                   ' of a record: its bytes
    Rich As Boolean                                ' of a record: it has texts, objects or arrays, which each side holds in a form of its own
    Dims As String                                 ' of a member of a record: its bounds
    Own As String                                  ' of an object in the component's own library: "_Class", or "*" for a class that it does not have
    Iid As String                                  ' of an object: its interface as IidText writes it
End Type
Private Type TwoLongs
    A As Long
    B As Long
End Type
Private Type OneDouble
    D As Double
End Type
Private Type OneSingle
    S As Single
End Type
Private Type OneCurrency
    C As Currency
End Type

Public ForLinux As Boolean                         ' the program is one for Linux
Public HasHosts As Boolean                         ' the program has ActiveX controls
Public Whole As Boolean                            ' the option -whole: everything is written, named or not
Public Folder As String                            ' where the project file is
Public Problems As String                          ' libraries that were not found, one per line
Public Parts As String                             ' the option -parts (Driver.mParts)
Private mIsPart As Boolean                         ' OpenLibrary found it there

Private mLib() As TypeLibrary
Private mLibGuid() As String
Private mLibShown() As Boolean                     ' a Reference= line names it: its names are the program's to use
Private mLibRef() As Boolean                       ' that line is a Reference= line,
Private mLibHosts() As Boolean                     ' or an Object= line: its controls can stand on forms
Private mLibKind() As Long                         ' the file it is in: 0 a mere description, 32 or 64: of Windows, made for so many bits, 1: of Linux
Private mKind As Long                              ' that of the file read last
Private mLibFirst() As Long                        ' where its types start in mType
Private mLibText() As TextBuilder                  ' its standard module
Private mLibCount As Long
Private mType() As TlbType
Private mTypeLib() As Long
Private mWanted() As Boolean
Private mTypeCount As Long
Private mQueue() As Long
Private mQueued As Long
Private mName() As String                          ' the program's identifiers, small letters
Private mNext() As Long
Private mHead(0 To 4095) As Long
Private mNames As Long

' What was written, one entry per module
Private mOutName() As String
Private mOutText() As String
Private mOutType() As Long                         ' the type in mType, or -1 for a library's standard module
Private mOutLib() As Long
Private mRecord() As Long                          ' per type: what RecordKind said, 0 before
Private mOutIds() As String                        ' a class's events: their numbers
Private mOutClass() As Boolean                     ' a class that ComServer wrote
Private mOutCount As Long
Private mAgain As New Collection                   ' Enums that have a name of an earlier one
Private mAgainLib As New Collection                ' and their libraries
Private mApps As New Collection                    ' the modules for objects that a program need not name
Private mAppLib As New Collection
Private mFaces As String                           ' " name name ": what the program implements, small letters
Private mFace As TextBuilder                       ' WriteFace: the functions that COM calls
Private mFaceName As String                        ' what they give the call to
Private mOwn As Long                               ' the library of the component that is made, -1: none
Private mServer As ComServer
Private mFaceAt As Long                            ' where WriteFace put what it wrote
Private mLibFile() As String                       ' the names of the libraries' files
Private mFar As String                             ' "|library.class|...": the ActiveX controls on the program's forms
Private mTexts As String                           ' "Library.Class|...": texts of the program that may name such controls
Private mSkip As String                            ' IsNew: names that are not written
Private mForward As TextBuilder                    ' WriteEvents: the procedures that hand the events of a control on
Private mOutHost() As Boolean                      ' the class that forms and programs see of a control
Private mStubs As New Collection                   ' controls whose library was not found: "library.class"
Private mAll As Boolean                            ' every member is written
Private mSlots As Long                             ' how many members the table has

Private Sub Class_Initialize()
    ReDim mRecord(0 To 15)
    mOwn = -1
    ReDim mLib(0 To 7): ReDim mLibGuid(0 To 7): ReDim mLibShown(0 To 7): ReDim mLibFirst(0 To 8): ReDim mLibText(0 To 7): ReDim mLibFile(0 To 7)
    ReDim mLibRef(0 To 7): ReDim mLibHosts(0 To 7): ReDim mLibKind(0 To 7): ReDim mOutHost(0 To 15)
    ReDim mType(0 To 255): ReDim mTypeLib(0 To 255): ReDim mWanted(0 To 255): ReDim mQueue(0 To 255)
    ReDim mName(0 To 1023): ReDim mNext(0 To 1023)
    ReDim mOutName(0 To 15): ReDim mOutText(0 To 15): ReDim mOutType(0 To 15): ReDim mOutLib(0 To 15): ReDim mOutIds(0 To 15): ReDim mOutClass(0 To 15)
End Sub

' ---------------------------------------------------------------- the program's names

Private Function SlotOf(ByRef Name As String) As Long
    Dim i As Long, h As Long
    For i = 1 To Len(Name)
        h = (h * 31& + AscW(Mid$(Name, i, 1))) And &HFFFFF
    Next
    SlotOf = h And 4095
End Function

Public Sub AddName(ByVal Name As String)
    Dim k As Long
    Name = LCase$(Name)
    If Not PutName(Name) Then Exit Sub
    If Not HasHosts Then Exit Sub
    ' (what may be an event's name in that of its handler)
    k = InStr(Name, "_")
    Do While k > 0
        If PutName("_:" & Mid$(Name, k + 1)) Then
        End If
        k = InStr(k + 1, Name, "_")
    Loop
End Sub

' A text of the program: "Library.Class" may be a control that Controls.Add makes.
Public Sub AddText(ByVal Text As String)
    Dim p() As String
    If Len(Text) > 100 Or InStr(Text, ".") = 0 Or InStr(Text, " ") > 0 Then Exit Sub
    p = Split(Text, ".")
    If UBound(p) > 2 Or p(0) = "" Or p(1) = "" Then Exit Sub
    If HasHosts Then AddName p(1)
    If LCase$(p(0)) <> "vb" Then If InStr(1, "|" & mTexts, "|" & Text & "|", vbTextCompare) = 0 Then mTexts = mTexts & Text & "|"
End Sub

' The one of them that is Text but for its case, or "".
Public Function TextLike(ByVal Text As String) As String
    Dim k As Long
    k = InStr(1, "|" & mTexts, "|" & Text & "|", vbTextCompare)
    If k > 0 Then TextLike = Mid$(mTexts, k, Len(Text))
End Function

' The controls on the program's forms: "|Library.Class|...".
Public Sub AddControls(ByVal List As String)
    mFar = LCase$(List)
    If mFar <> "" Then HasHosts = True
End Sub

' False: the name was there. (Name is in small letters.)
Private Function PutName(ByRef Name As String) As Boolean
    Dim h As Long
    If HasName(Name) Then Exit Function
    PutName = True
    mNames = mNames + 1
    If mNames > UBound(mName) Then ReDim Preserve mName(0 To mNames * 2): ReDim Preserve mNext(0 To mNames * 2)
    h = SlotOf(Name)
    mName(mNames) = Name
    mNext(mNames) = mHead(h)
    mHead(h) = mNames
End Function

' The program has Implements Name.
Public Sub AddImplements(ByVal Name As String)
    mFaces = mFaces & " " & LCase$(Name) & " "
End Sub

Private Function HasName(ByRef Name As String) As Boolean
    Dim i As Long
    i = mHead(SlotOf(Name))
    Do While i <> 0
        If mName(i) = Name Then HasName = True: Exit Function
        i = mNext(i)
    Loop
End Function

Private Function IsNamed(ByVal Name As String) As Boolean
    If Whole Or mAll Or Not mFace Is Nothing Then IsNamed = True Else IsNamed = HasName(LCase$(Name))
End Function

' The first constant or function of library L with this name: it is the one a program means that writes the name alone.
Private Function IsFirst(ByVal L As Long, ByVal Name As String) As Boolean
    IsFirst = PutName(L & ":" & LCase$(Name))
End Function

' ---------------------------------------------------------------- the libraries

' The value of a Reference= line: *\G{GUID}#major.minor#lcid#path#description (numbers in hexadecimal). Its line in the project file for errors.
Public Sub AddReference(ByVal Value As String, ByVal Place As String)
    Dim p() As String, v() As String, guid As String, k As Long
    If Left$(Value, 3) = "*\A" Then
        k = OpenProject(Mid$(Value, 4), Place)
        If k >= 0 Then mLibShown(k) = True: mLibRef(k) = True
        Exit Sub
    End If
    p = Split(Value, "#")
    k = InStr(p(0), "{")
    If k = 0 Or UBound(p) < 3 Then
        Problems = Problems & Place & "a reference names a type library: *\G{GUID}#1.0#0#file#description" & vbLf
        Exit Sub
    End If
    guid = UCase$(Mid$(p(0), k + 1, 36))
    If guid = STDOLE_ID Or guid = STDFMT_ID Or guid = BIND_ID Then Exit Sub           ' (every project has the first; their classes are std-lib's)
    v = Split(p(1) & ".0", ".")
    k = OpenLibrary(guid, HexNumber(v(0)), HexNumber(v(1)), HexNumber(p(2)), p(3), False)
    If k < 0 Then
        Problems = Problems & Place & "the type library " & p(UBound(p)) & " (" & p(3) & ") was not found" & vbLf
    Else
        mLibShown(k) = True
        mLibRef(k) = True
    End If
End Sub

' The value of an Object= line: {GUID}#major.minor#lcid; file. Its controls can stand on forms.
Public Sub AddHost(ByVal Value As String, ByVal Place As String)
    Dim p() As String, v() As String, file As String, k As Long, guid As String
    HasHosts = True
    If Left$(Value, 3) = "*\A" Then
        k = OpenProject(Trim$(Split(Mid$(Value, 4) & ";", ";")(0)), Place)
        If k >= 0 Then mLibShown(k) = True: mLibHosts(k) = True
        Exit Sub
    End If
    file = Trim$(Mid$(Value, InStrRev(Value, ";") + 1))
    p = Split(Value, "#")
    k = InStr(p(0), "{")
    If k = 0 Or UBound(p) < 2 Then
        Problems = Problems & Place & "an Object line names a library of controls: {GUID}#1.0#0; file" & vbLf
        Exit Sub
    End If
    guid = UCase$(Mid$(p(0), k + 1, 36))
    v = Split(p(1) & ".0", ".")
    k = OpenLibrary(guid, HexNumber(v(0)), HexNumber(v(1)), Val(p(2)), file, True)
    If k < 0 Then
        Problems = Problems & Place & "the ActiveX controls of " & file & " were not found: the file is not registered and not beside the project" & vbLf
        Exit Sub
    End If
    mLibShown(k) = True
    mLibHosts(k) = True
    If mIsPart Then Exit Sub
    If ForLinux Then
        If mLibKind(k) >= 32 And Not HasLinuxFile(file) Then Problems = Problems & Place & file & _
            " is for Windows only: on Linux its controls give error 339, unless a component that UBE-Basic made of the same source (" & BaseOf(file) & ".so) is beside the program" & vbLf
    ElseIf mLibKind(k) = 32 And Not HasClass64(k) Then
        Problems = Problems & Place & file & " is made for 32 bits: a 64-bit program cannot load it, and its controls give error 339" & vbLf
    End If
End Sub

' The controls that forms can have, for a designer: "Library.Class|..."
Public Function HostClasses() As String
    Dim k As Long, i As Long, t As Long
    For k = 0 To mLibCount - 1
        If mLibHosts(k) Then
            For i = 0 To mLib(k).TypeCount - 1
                t = mLibFirst(k) + i
                ' (&H10: hidden)
                If mType(t).Kind = TKIND_COCLASS And (mType(t).Flags And (FLAG_CONTROL Or &H10)) = FLAG_CONTROL Then HostClasses = HostClasses & mLib(k).LibName & "." & mType(t).Name & "|"
            Next
        End If
    Next
End Function

Private Function BaseOf(ByVal File As String) As String
    BaseOf = File
    If InStrRev(File, ".") > 0 Then BaseOf = Left$(File, InStrRev(File, ".") - 1)
End Function

Private Function HasLinuxFile(ByVal File As String) As Boolean
    Dim p As String
    p = BaseOf(File) & ".so"
    If PathSeparator() = "/" Then p = Replace(p, "\", "/")
    HasLinuxFile = FileExists(p) Or FileExists(Folder & PathSeparator() & p) Or FileExists(Folder & PathSeparator() & Mid$(p, InStrRev(p, PathSeparator()) + 1))
End Function

' Windows knows a file for 64 bits of a control in library K, whatever the library itself is in.
Private Function HasClass64(ByVal K As Long) As Boolean
    Dim i As Long, t As Long, p As String, b() As Byte
    For i = 0 To mLib(K).TypeCount - 1
        t = mLibFirst(K) + i
        If mType(t).Kind = TKIND_COCLASS And (mType(t).Flags And FLAG_CONTROL) <> 0 Then
            p = RegistryText("CLSID\{" & mType(t).Guid & "}\InprocServer32")
            If p <> "" Then If FileExists(p) Then If ReadBytesFile(p, b) > 64 Then If KindOfFile(b) = 64 Then HasClass64 = True: Exit Function
        End If
    Next
End Function

' 32 or 64: a file of Windows, made for so many bits; 1: one of Linux; 0: neither.
Private Function KindOfFile(ByRef B() As Byte) As Long
    Dim pe As Long
    On Error GoTo Bad                   ' (a place outside the file)
    If B(0) = 127 And B(1) = 69 And B(2) = 76 And B(3) = 70 Then KindOfFile = 1: Exit Function
    If B(0) <> 77 Or B(1) <> 90 Then Exit Function
    pe = LongOf(B, 60)
    If LongOf(B, pe) <> &H4550& Then Exit Function
    KindOfFile = IIf(WordOf(B, pe + 4) = &H14C&, 32, 64)
Bad:
End Function

' Type T is an ActiveX control that forms can have.
Private Function IsHosted(ByVal T As Long) As Boolean
    Dim L As Long
    L = mTypeLib(T)
    If mType(T).Kind <> TKIND_COCLASS Then Exit Function
    If Not mLibHosts(L) Then Exit Function
    IsHosted = (mType(T).Flags And FLAG_CONTROL) <> 0
    If Not IsHosted Then IsHosted = InStr(mFar, "|" & LCase$(mLib(L).LibName & "." & mType(T).Name) & "|") > 0
    If Not IsHosted Then IsHosted = InStr(mFar, "|" & LCase$(mLib(L).LibName & "ctl." & mType(T).Name) & "|") > 0
End Function

' What others see of the component that is made: it gets the modules for it.
Public Function AddOwn(ByVal Server As ComServer) As Boolean
    Dim b() As Byte, n As Long, tl As TypeLibrary
    n = Server.ToBytes(b)
    Set tl = New TypeLibrary
    If Not tl.Load(b, n) Then Problems = Problems & "ubec: internal error: the component's type library cannot be read" & vbLf: Exit Function
    Set mServer = Server
    mOwn = KeepLibrary(tl, Server.LibGuid)
    AddOwn = True
End Function

' The name that marks library L.
Private Function MarkOf(ByVal L As Long) As String
    If L = mOwn Then MarkOf = MADE_LIB Else MarkOf = mLib(L).LibName
End Function

Private Function HexNumber(ByVal Text As String) As Long
    If Text <> "" And Len(Text) < 8 Then HexNumber = Val("&H" & Text & "&")
End Function

' The library of a component that is made from the project in the file Path, as VB6 writes it for the projects of a group; -1: it is not made yet.
Private Function OpenProject(ByVal Path As String, ByVal Place As String) As Long
    Dim rows() As String, w() As String, i As Long, tl As TypeLibrary, pr As ProjectFile, made As String
    OpenProject = -1
    If PathSeparator() = "/" Then Path = Replace(Path, "\", "/")
    If Not (Mid$(Path, 2, 1) = ":" Or Left$(Path, 1) = PathSeparator()) Then Path = Folder & PathSeparator() & Path
    rows = Split(Parts, vbLf)
    For i = 0 To UBound(rows)
        w = Split(rows(i) & vbTab & vbTab, vbTab)
        If w(2) <> "" Then
            If PathKey(w(2)) = PathKey(Path) Then
                Set tl = ReadLibrary(w(1), "")
                If Not tl Is Nothing Then tl.FileName = w(0): OpenProject = TakeLibrary(tl): Exit Function
            End If
        End If
    Next
    Set pr = New ProjectFile
    made = pr.Load(Path, False)
    If made <> "" Then Problems = Problems & Place & made & vbLf: Exit Function
    made = pr.ExeName
    If made = "" Then made = Left$(Path, InStrRev(Path, PathSeparator())) & pr.Name & ".dll"
    Set tl = ReadEither(made, "")
    If tl Is Nothing Then
        Problems = Problems & Place & "the project " & pr.Name & " has to be made first: its file " & made & " was not found" & vbLf
    Else
        OpenProject = TakeLibrary(tl)
    End If
End Function

' The library that Parts has instead of the one with this GUID, or in a file of this name; Nothing: none.
Private Function PartLibrary(ByVal Guid As String, ByVal Path As String) As TypeLibrary
    Dim rows() As String, w() As String, i As Long, pass As Long
    rows = Split(Parts, vbLf)
    Path = Replace(Path, "/", "\")
    Path = LCase$(BaseOf(Mid$(Path, InStrRev(Path, "\") + 1)))
    For pass = 1 To 2
        For i = 0 To UBound(rows)
            w = Split(rows(i) & vbTab, vbTab)
            If w(1) <> "" Then
                If pass = 1 Then
                    Set PartLibrary = ReadLibrary(w(1), Guid)
                ElseIf LCase$(BaseOf(w(0))) = Path Then
                    Set PartLibrary = ReadLibrary(w(1), "")
                End If
                If Not PartLibrary Is Nothing Then PartLibrary.FileName = w(0): Exit Function
            End If
        Next
    Next
End Function

Private Function TakeLibrary(ByVal Lib1 As TypeLibrary) As Long
    Dim i As Long
    For i = 0 To mLibCount - 1
        If mLibGuid(i) = Lib1.LibGuid Then TakeLibrary = i: Exit Function
    Next
    TakeLibrary = KeepLibrary(Lib1, Lib1.LibGuid)
    mLibKind(TakeLibrary) = mKind
    mLibFile(TakeLibrary) = Lib1.FileName
End Function

' The number of the library, read now or before; -1: it was not found.
Private Function OpenLibrary(ByVal Guid As String, ByVal Major As Long, ByVal Minor As Long, ByVal Lcid As Long, ByVal Path As String, _
    ByRef Other As Boolean) As Long
    Dim i As Long, p As String, tl As TypeLibrary
    mIsPart = False
    For i = 0 To mLibCount - 1
        If mLibGuid(i) = Guid Then OpenLibrary = i: Exit Function
    Next
    If Parts <> "" Then
        Set tl = PartLibrary(Guid, Path)
        If Not tl Is Nothing Then mIsPart = True: OpenLibrary = TakeLibrary(tl): Exit Function
    End If
    p = RegisteredPath(Guid, Major, Minor, Lcid)
    If p <> "" Then Set tl = ReadLibrary(p, Guid)
    If tl Is Nothing And Path <> "" Then
        If PathSeparator() = "/" Then Path = Replace(Path, "\", "/")
        p = Path
        If Not (Mid$(p, 2, 1) = ":" Or Left$(p, 1) = PathSeparator()) Then p = Folder & PathSeparator() & p
        Set tl = ReadEither(p, Guid)
        ' the file beside the project
        If tl Is Nothing Then
            i = InStrRev(Path, "\")
            If InStrRev(Path, "/") > i Then i = InStrRev(Path, "/")
            Set tl = ReadEither(Folder & PathSeparator() & Mid$(Path, i + 1), Guid)
            ' (of ActiveX controls one that was made again and has another GUID now does as well)
            If tl Is Nothing And Other Then
                Set tl = ReadEither(Folder & PathSeparator() & Mid$(Path, i + 1), "")
                If Not tl Is Nothing Then
                    Guid = tl.LibGuid
                    For i = 0 To mLibCount - 1
                        If mLibGuid(i) = Guid Then OpenLibrary = i: Exit Function
                    Next
                End If
            End If
        End If
    End If
    OpenLibrary = -1
    If tl Is Nothing Then Exit Function
    OpenLibrary = KeepLibrary(tl, Guid)
    mLibKind(OpenLibrary) = mKind
    mLibFile(OpenLibrary) = tl.FileName
End Function

' The file that Windows' registry names for the library, "" when it names none: of the same major version, the minor one asked for or the
' newest; made for 64 bits rather than for 32; for the language asked for, or any.
Private Function RegisteredPath(ByVal Guid As String, ByVal Major As Long, ByVal Minor As Long, ByVal Lcid As Long) As String
    Dim root As String, i As Long, k As String, v() As String, best As Long, p As String, w As Variant
    root = "TypeLib\{" & Guid & "}"
    best = -1
    For i = 0 To 1000
        k = RegistryKey(root, i)
        If k = "" Then Exit For
        v = Split(k & ".0", ".")
        If HexNumber(v(0)) = Major Then
            If HexNumber(v(1)) = Minor Then p = k: Exit For
            If HexNumber(v(1)) > best Then best = HexNumber(v(1)): p = k
        End If
    Next
    If p = "" Then Exit Function
    root = root & "\" & p
    For Each w In Array("win64", "win32")
        RegisteredPath = RegistryText(root & "\" & LCase$(Hex$(Lcid)) & "\" & w)
        If RegisteredPath = "" Then RegisteredPath = RegistryText(root & "\0\" & w)
        i = 0
        Do While RegisteredPath = ""
            k = RegistryKey(root, i)
            If k = "" Then Exit Do
            RegisteredPath = RegistryText(root & "\" & k & "\" & w)
            i = i + 1
        Loop
        If RegisteredPath <> "" Then Exit Function
    Next
End Function

Private Function KeepLibrary(ByVal Found As TypeLibrary, ByVal Guid As String) As Long
    Dim k As Long, i As Long, n As Long
    k = mLibCount
    If k > UBound(mLib) Then
        n = k * 2
        ReDim Preserve mLib(0 To n): ReDim Preserve mLibGuid(0 To n): ReDim Preserve mLibShown(0 To n): ReDim Preserve mLibFirst(0 To n + 1)
        ReDim Preserve mLibText(0 To n): ReDim Preserve mLibFile(0 To n)
        ReDim Preserve mLibRef(0 To n): ReDim Preserve mLibHosts(0 To n): ReDim Preserve mLibKind(0 To n)
    End If
    Set mLib(k) = Found
    mLibGuid(k) = Guid
    mLibFirst(k) = mTypeCount
    Set mLibText(k) = New TextBuilder
    n = mTypeCount + Found.TypeCount
    If n > UBound(mType) Then
        ReDim Preserve mType(0 To n * 2): ReDim Preserve mTypeLib(0 To n * 2): ReDim Preserve mWanted(0 To n * 2)
    End If
    For i = 0 To Found.TypeCount - 1
        Found.ReadType i, mType(mTypeCount + i)
        mTypeLib(mTypeCount + i) = k
    Next
    mTypeCount = n
    mLibCount = k + 1
    KeepLibrary = k
End Function

' The library of the older component that a project names.
Public Function OlderLibrary(ByVal Path As String) As TypeLibrary
    Set OlderLibrary = ReadEither(Path, "")
End Function

' The library in the file Path; a component is there for the other system only, perhaps (name.dll, name.so).
Private Function ReadEither(ByVal Path As String, ByVal Guid As String) As TypeLibrary
    Set ReadEither = ReadLibrary(Path, Guid)
    If Not ReadEither Is Nothing Then Exit Function
    If LCase$(Right$(Path, 4)) = ".dll" Or LCase$(Right$(Path, 4)) = ".ocx" Then
        Set ReadEither = ReadLibrary(Left$(Path, Len(Path) - 4) & ".so", Guid)
    ElseIf LCase$(Right$(Path, 3)) = ".so" Then
        Set ReadEither = ReadLibrary(Left$(Path, Len(Path) - 3) & ".dll", Guid)
        If ReadEither Is Nothing Then Set ReadEither = ReadLibrary(Left$(Path, Len(Path) - 3) & ".ocx", Guid)
    End If
End Function

' The library in the file Path (a type library, or a program or DLL that holds one; "\2" after the name: its second), Nothing when it is not there.
Private Function ReadLibrary(ByVal Path As String, ByVal Guid As String) As TypeLibrary
    Dim b() As Byte, n As Long, tl As TypeLibrary, k As Long, number As Long, kind As Long, t As TlbType
    number = 0
    If Not FileExists(Path) Then
        k = InStrRev(Path, PathSeparator())
        If k = 0 Then Exit Function
        number = Val(Mid$(Path, k + 1))
        If number < 1 Or Mid$(Path, k + 1) <> CStr(number) Then Exit Function
        Path = Left$(Path, k - 1)
        If Not FileExists(Path) Then Exit Function
    End If
    n = ReadBytesFile(Path, b)
    If n < 84 Then Exit Function
    kind = KindOfFile(b)
    If b(0) = 77 And b(1) = 90 Then
        n = TakeResource(b, n, number)
        If n = 0 Then Exit Function
    ElseIf b(0) = 127 And b(1) = 69 And b(2) = 76 And b(3) = 70 Then
        n = TakeSection(b, n)
        If n = 0 Then Exit Function
    End If
    Set tl = New TypeLibrary
    If Not tl.Load(b, n) Then Exit Function
    tl.FullName = Path
    tl.FileName = Mid$(Path, InStrRev(Path, PathSeparator()) + 1)
    If InStr(tl.FileName, "\") > 0 Then tl.FileName = Mid$(tl.FileName, InStrRev(tl.FileName, "\") + 1)
    ' (programs know a component by the name it has on Windows: OleAut.OleOpen)
    If tl.LibGuid <> Guid And Guid <> "" Then Exit Function
    If LCase$(Right$(tl.FileName, 3)) = ".so" Then
        number = 0
        For k = 0 To tl.TypeCount - 1
            tl.ReadType k, t
            If t.Kind = TKIND_COCLASS And (t.Flags And FLAG_CONTROL) <> 0 Then number = 1
        Next
        tl.FileName = Left$(tl.FileName, Len(tl.FileName) - 3) & IIf(number = 0, ".dll", ".ocx")
    End If
    mKind = kind
    Set ReadLibrary = tl
End Function

' Of a program or DLL in B (N bytes): its type library number Number (0: the first) becomes the start of B; how many bytes, 0: it has none.
Private Function TakeResource(ByRef B() As Byte, ByVal N As Long, ByVal Number As Long) As Long
    Dim pe As Long, opt As Long, root As Long, sections As Long, count As Long, i As Long, k As Long, at As Long, p As Long, size As Long, d As Long
    On Error GoTo Bad                   ' (a place outside the file)
    pe = LongOf(B, 60)
    If LongOf(B, pe) <> &H4550& Then Exit Function
    count = WordOf(B, pe + 6)
    opt = pe + 24
    sections = opt + WordOf(B, pe + 20)
    If WordOf(B, opt) = &H20B& Then k = opt + 112 Else k = opt + 96
    root = PlaceOf(B, LongOf(B, k + 16), sections, count)
    If root = 0 Then Exit Function
    ' the kind, the number, the language
    For i = 0 To WordOf(B, root + 12) - 1
        p = LongOf(B, root + 16 + 8 * i)
        If p < 0 Then
            If NameIs(B, root + (p And &H7FFFFFFF), "TYPELIB") Then at = root + (LongOf(B, root + 20 + 8 * i) And &H7FFFFFFF): Exit For
        End If
    Next
    If at = 0 Then Exit Function
    k = -1
    For i = 0 To WordOf(B, at + 12) + WordOf(B, at + 14) - 1
        If Number = 0 Or LongOf(B, at + 16 + 8 * i) = Number Then k = LongOf(B, at + 20 + 8 * i): Exit For
    Next
    If k = -1 Then Exit Function
    at = root + (k And &H7FFFFFFF)
    at = root + LongOf(B, at + 20)
    p = PlaceOf(B, LongOf(B, at), sections, count)
    size = LongOf(B, at + 4)
    If p = 0 Or size < 0 Or p > N - size Then Exit Function
    For d = 0 To size - 1
        B(d) = B(p + d)
    Next
    TakeResource = size
Bad:
End Function

' The same for a component for Linux (N bytes in B): the section that Driver.BuildLinux makes.
Private Function TakeSection(ByRef B() As Byte, ByVal N As Long) As Long
    Dim heads As Long, count As Long, names As Long, i As Long, k As Long, p As Long, size As Long, name As String
    On Error GoTo Bad                   ' (a place outside the file)
    heads = LongOf(B, 40)
    count = WordOf(B, 60)
    names = LongOf(B, heads + 64 * WordOf(B, 62) + 24)
    For i = 0 To count - 1
        p = names + LongOf(B, heads + 64 * i)
        name = ""
        Do While B(p) <> 0 And Len(name) < 20
            name = name & Chr$(B(p))
            p = p + 1
        Loop
        If name = TYPELIB_SECTION Then
            p = LongOf(B, heads + 64 * i + 24)
            size = LongOf(B, heads + 64 * i + 32)
            If p < size Or p > N - size Then Exit Function
            For k = 0 To size - 1
                B(k) = B(p + k)
            Next
            TakeSection = size
            Exit Function
        End If
    Next
Bad:
End Function

Private Function NameIs(ByRef B() As Byte, ByVal At As Long, ByVal Name As String) As Boolean
    Dim i As Long
    If WordOf(B, At) <> Len(Name) Then Exit Function
    For i = 1 To Len(Name)
        If WordOf(B, At + 2 * i) <> AscW(Mid$(Name, i, 1)) Then Exit Function
    Next
    NameIs = True
End Function

' Where in the file the address Rva is, 0: nowhere.
Private Function PlaceOf(ByRef B() As Byte, ByVal Rva As Long, ByVal Sections As Long, ByVal Count As Long) As Long
    Dim i As Long, s As Long, start As Long
    If Rva = 0 Then Exit Function
    For i = 0 To Count - 1
        s = Sections + 40 * i
        start = LongOf(B, s + 12)
        If Rva >= start And Rva - start < LongOf(B, s + 16) Then PlaceOf = LongOf(B, s + 20) + Rva - start: Exit Function
    Next
End Function

Private Function WordOf(ByRef B() As Byte, ByVal At As Long) As Long
    WordOf = B(At) + B(At + 1) * 256&
End Function

Private Function LongOf(ByRef B() As Byte, ByVal At As Long) As Long
    LongOf = B(At) + B(At + 1) * 256& + B(At + 2) * 65536 + (B(At + 3) And 127) * 16777216
    If B(At + 3) > 127 Then LongOf = LongOf Or &H80000000
End Function

' ---------------------------------------------------------------- types

' The type that Ref in library L means; -1: none, SOME_OBJECT: one of a library that is not here.
Private Function Locate(ByVal L As Long, ByVal Ref As Long) As Long
    Dim guid As String, major As Long, minor As Long, file As String, k As Long, i As Long, id As String
    Locate = -1
    If Ref = -1 Then Exit Function
    If Not mLib(L).RefOutside(Ref) Then
        i = mLib(L).RefIndex(Ref)
        If i >= 0 And i < mLib(L).TypeCount Then Locate = mLibFirst(L) + i
        Exit Function
    End If
    Locate = SOME_OBJECT
    mLib(L).RefLibrary Ref, guid, major, minor, file
    k = OpenLibrary(guid, major, minor, 0, file, False)
    If k < 0 Then Exit Function
    i = mLib(L).RefIndex(Ref)
    If i >= 0 Then
        If i < mLib(k).TypeCount Then Locate = mLibFirst(k) + i
        Exit Function
    End If
    id = mLib(L).RefGuid(Ref)
    For i = 0 To mLib(k).TypeCount - 1
        If mType(mLibFirst(k) + i).Guid = id Then Locate = mLibFirst(k) + i: Exit Function
    Next
End Function

' The name of type T that no program can write and the lookups of Compilation know.
Private Function Marked(ByVal T As Long) As String
    Marked = "[" & COM_MARK & MarkOf(mTypeLib(T)) & COM_MARK & mType(T).Name & "]"
End Function

Private Sub Want(ByVal T As Long)
    If mWanted(T) Then Exit Sub
    mWanted(T) = True
    If mQueued > UBound(mQueue) Then ReDim Preserve mQueue(0 To mQueued * 2)
    mQueue(mQueued) = T
    mQueued = mQueued + 1
End Sub

' What the description Desc of library L is for UBE.
Private Sub MapDesc(ByVal L As Long, ByVal Desc As Long, ByRef M As Mapped)
    Dim t As Long, k As Long, inner As Mapped, steps As Long
    M.Kind = MK_NONE: M.Level = 0: M.Text = "": M.Size = 0: M.Own = "": M.Rich = False: M.Dims = "": M.Iid = ""
    Do
        steps = steps + 1
        If steps > 50 Then M.Kind = MK_NONE: Exit Sub
        M.Vt = mLib(L).DescVt(Desc)
        Select Case M.Vt
        Case VT_PTR
            M.Level = M.Level + 1
            Desc = mLib(L).DescInner(Desc)
        Case VT_USERDEFINED
            t = Locate(L, mLib(L).DescRef(Desc))
            If t = -1 Then Exit Sub
            If t = SOME_OBJECT Then
                If M.Level > 0 Then SetObject M, "Object" Else M.Kind = MK_NUMBER: M.Text = "Long": M.Vt = 3
                Exit Do
            End If
            Select Case mType(t).Kind
            Case TKIND_ALIAS
                L = mTypeLib(t)
                Desc = mType(t).Base
            Case TKIND_ENUM
                M.Kind = MK_NUMBER: M.Text = "Long": M.Vt = 3
                Exit Do
            Case TKIND_INTERFACE, TKIND_DISPATCH, TKIND_COCLASS
                If mLibGuid(mTypeLib(t)) = STDOLE_ID Then
                    SetObject M, "Object"
                    M.Size = 1                                       ' (it may be a font or a picture: see ComArg)
                ElseIf mTypeLib(t) = mOwn Then
                    M.Own = mType(t).Name
                    If mType(t).Kind = TKIND_COCLASS Then M.Own = "_" & M.Own
                    SetObject M, "[" & COM_MARK & OWN_LIB & COM_MARK & Mid$(M.Own, 2) & "]"
                Else
                    Want t
                    SetObject M, Marked(t)
                    k = t
                    If mType(t).Kind = TKIND_COCLASS Then k = DefaultOf(t, False)
                    If k >= 0 Then M.Iid = IidText(mType(k).Guid)
                End If
                Exit Do
            Case TKIND_RECORD
                If RecordKind(t) = RK_NONE Then Exit Sub
                M.Rich = (mRecord(t) = RK_RICH)
                If mTypeLib(t) <> mOwn Then Want t
                M.Kind = MK_RECORD: M.Text = Marked(t)
                If mTypeLib(t) = mOwn Then M.Text = "[" & COM_MARK & OWN_LIB & COM_MARK & mType(t).Name & "]"
                M.Kind = MK_RECORD: M.Size = mType(t).Size
                Exit Do
            Case Else
                If M.Level = 0 Then Exit Sub
                M.Kind = MK_NUMBER: M.Text = "LongPtr": M.Vt = VT_I8
                M.Level = M.Level - 1
                Exit Do
            End Select
        Case VT_SAFEARRAY
            MapDesc L, mLib(L).DescInner(Desc), inner
            If inner.Level > 0 Then Exit Sub
            Select Case inner.Kind
            Case MK_NONE, MK_RECORD, MK_WIDE, MK_NARROW: Exit Sub
            End Select
            M.Kind = MK_ARRAY: M.Text = inner.Text: M.Own = inner.Own
            If inner.Kind = MK_OBJECT And M.Own = "" Then M.Text = ClassText(L, mLib(L).DescInner(Desc), M.Text)
            Exit Do
        Case Else
            MapSimple M
            If M.Kind = MK_NONE Then Exit Sub
            Exit Do
        End Select
    Loop
    ' the address of an address
    If M.Level > 1 Then M.Kind = MK_NUMBER: M.Text = "LongPtr": M.Vt = VT_I8: M.Level = 1
    If M.Level < 0 Then M.Kind = MK_NONE
End Sub

' The class whose main interface the description Desc of library L points to, or Text. (An array of the one is no array of the other, and programs
' say Cell, not _Cell.)
Private Function ClassText(ByVal L As Long, ByVal Desc As Long, ByVal Text As String) As String
    Dim t As Long, k As Long
    ClassText = Text
    If mLib(L).DescVt(Desc) <> VT_PTR Then Exit Function
    Desc = mLib(L).DescInner(Desc)
    If mLib(L).DescVt(Desc) <> VT_USERDEFINED Then Exit Function
    t = Locate(L, mLib(L).DescRef(Desc))
    If t < 0 Then Exit Function
    If mType(t).Kind <> TKIND_INTERFACE And mType(t).Kind <> TKIND_DISPATCH Then Exit Function
    L = mTypeLib(t)
    If mLibGuid(L) = STDOLE_ID Then Exit Function
    For k = mLibFirst(L) To mTypeCount - 1
        If mTypeLib(k) <> L Then Exit For
        If mType(k).Kind = TKIND_COCLASS Then
            If DefaultOf(k, False) = t Then Want k: ClassText = Marked(k): Exit Function
        End If
    Next
End Function

Private Sub SetObject(ByRef M As Mapped, ByVal Text As String)
    M.Kind = MK_OBJECT
    M.Text = Text
    M.Vt = 9
    M.Level = M.Level - 1
End Sub

Private Sub MapSimple(ByRef M As Mapped)
    M.Kind = MK_NUMBER
    Select Case M.Vt
    Case 2, 18: M.Text = "Integer"
    Case 3, 10, 19, 22, 23, VT_HRESULT: M.Text = "Long"
    Case 4: M.Text = "Single": M.Kind = MK_FLOAT
    Case VT_R8: M.Text = "Double": M.Kind = MK_FLOAT
    Case VT_CY: M.Text = "Currency": M.Kind = MK_CURRENCY
    Case VT_DATE: M.Text = "Date": M.Kind = MK_FLOAT
    Case VT_BSTR: M.Text = "String": M.Kind = MK_TEXT
    Case 9, 13
        M.Text = "Object": M.Kind = MK_OBJECT
        M.Iid = IIf(M.Vt = 9, "&H20400^", "0^") & ", &H46000000000000C0^"      ' IDispatch, IUnknown: for ComNear
    Case 11: M.Text = "Boolean"
    Case 12: M.Text = "Variant": M.Kind = MK_VARIANT
    Case 14: M.Text = "Decimal": M.Kind = MK_DECIMAL
    Case 16, 17: M.Text = "Byte"
    Case VT_I8, VT_UI8: M.Text = "LongLong"
    Case 37, 38: M.Text = "LongPtr"
    Case VT_VOID
        If M.Level = 0 Then M.Kind = MK_NONE: Exit Sub
        M.Text = "LongPtr": M.Level = M.Level - 1
    Case 30: M.Text = "String": M.Kind = MK_NARROW
    Case 31: M.Text = "String": M.Kind = MK_WIDE
    Case Else: M.Kind = MK_NONE
    End Select
End Sub

' What a record is for UBE: plain when a Type holds it in the same form as the other side.
Private Function RecordKind(ByVal T As Long) As Long
    Dim f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long, M As Mapped, kind As Long
    If UBound(mRecord) < UBound(mType) Then ReDim Preserve mRecord(0 To UBound(mType))
    If mRecord(T) <> 0 Then RecordKind = mRecord(T): Exit Function
    RecordKind = RK_NONE
    kind = RK_PLAIN
    mRecord(T) = RK_NONE
    mLib(mTypeLib(T)).ReadParts T - mLibFirst(mTypeLib(T)), mType(T), f, p, v
    For i = 0 To mType(T).VarCount - 1
        MapMember mTypeLib(T), v(i).Desc, M
        Select Case M.Kind
        Case MK_NUMBER, MK_FLOAT, MK_CURRENCY, MK_DECIMAL
        Case MK_RECORD: If M.Rich Then kind = RK_RICH
        Case MK_TEXT, MK_VARIANT, MK_ARRAY: kind = RK_RICH
        Case MK_OBJECT: kind = RK_RICH
        Case Else: Exit Function
        End Select
    Next
    If mType(T).VarCount = 0 Then Exit Function
    mRecord(T) = kind
    RecordKind = kind
End Function

' The procedure that turns the rich record M of others into a Type, or back.
Private Function Turner(ByVal How As String, ByRef M As Mapped) As String
    Dim p As Long
    p = InStrRev(M.Text, COM_MARK)
    Turner = Left$(M.Text, p) & How & Mid$(M.Text, p + 1)
    If Left$(Turner, 3) = "[" & COM_MARK & OWN_LIB Then Turner = "[" & COM_MARK & MADE_LIB & Mid$(Turner, 4)
End Function

' Writes both for the record T: [@in_T] P, R reads the one at P into R; [@out_T] P, R, Fresh writes R there, where another one is when Fresh is 0; 2: only frees that one.
' (The members have the same places on both sides.)
Private Sub WriteTurners(ByVal T As Long)
    Dim f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long, k As Long, L As Long, M As Mapped, d() As String, loops As String, ends As String
    Dim e As String, at As String, ins As String, outs As String, index As String, ty As String, nm As String, used As String
    L = mTypeLib(T)
    mLib(L).ReadParts T - mLibFirst(L), mType(T), f, p, v
    For i = 0 To mType(T).VarCount - 1
        MapMember L, v(i).Desc, M
        loops = "": ends = "": index = ""
        If M.Dims <> "" Then
            d = Split(M.Dims, ", ")
            For k = 0 To UBound(d)
                loops = loops & "For [@i" & k & "] = " & d(k) & vbLf
                ends = "Next" & vbLf & ends
                index = index & IIf(k = 0, "", ", ") & "[@i" & k & "]"
                If InStr(used, "[@i" & k & "]") = 0 Then used = used & "Dim [@i" & k & "] As Long" & vbLf
            Next
            index = "(" & index & ")"
        End If
        e = "[@r].[" & v(i).Name & "]" & index
        at = "[@p] + VarPtr(" & e & ") - VarPtr([@r])"
        ins = ins & loops: outs = outs & loops
        Select Case M.Kind
        Case MK_TEXT
            ins = ins & e & " = ComText(MemLongLong(" & at & "))" & vbLf
            outs = outs & "ComTextBack " & at & ", StrPtr(" & e & "), [@f]" & vbLf
        Case MK_VARIANT
            ins = ins & "ComVariant VarPtr(" & e & "), " & at & vbLf
            outs = outs & "ComVariantBack " & at & ", VarPtr(" & e & "), [@f]" & vbLf
        Case MK_OBJECT
            If M.Own <> "" Then
                ins = ins & "Set " & e & " = " & Taken(M, "MemLongLong(" & at & ")") & vbLf
                outs = outs & Given(M, "[@g" & i & "]", e) & "ComObjectBack " & at & ", VarPtr([@g" & i & "]), [@f]" & vbLf
            Else
                ins = ins & Taker(M) & "VarPtr(" & e & "), MemLongLong(" & at & ")" & vbLf
                outs = outs & "ComObjectBack " & at & ", VarPtr(" & e & "), [@f]" & vbLf
            End If
        Case MK_ARRAY
            ' (an array has no VarPtr)
            ins = ins & ArrayIn(M, e, "MemLongLong([@p] + ComPlace(" & e & ") - VarPtr([@r]))")
            outs = outs & ArrayBack(M, "[@p] + ComPlace(" & e & ") - VarPtr([@r])", e, "[@f]")
        Case Else
            If M.Kind = MK_RECORD And M.Rich Then
                ins = ins & Turner("@in_", M) & " " & at & ", " & e & vbLf
                outs = outs & Turner("@out_", M) & " " & at & ", " & e & ", [@f]" & vbLf
            Else
                ins = ins & "MemCopy VarPtr(" & e & "), " & at & ", " & SizeOf(M) & vbLf
                outs = outs & "MemCopy " & at & ", VarPtr(" & e & "), " & SizeOf(M) & vbLf
            End If
        End Select
        ins = ins & ends: outs = outs & ends
    Next
    nm = mType(T).Name
    ty = "[" & nm & "]"
    If L = mOwn Then ty = "[" & COM_MARK & OWN_LIB & COM_MARK & nm & "]"
    mLibText(L).Append "Public Sub [@in_" & nm & "](ByVal [@p] As LongPtr, ByRef [@r] As " & ty & ")" & vbLf & "Dim [@n] As " & ty & vbLf & used & "[@r] = [@n]" & vbLf & ins & "End Sub" & vbLf
    mLibText(L).Append "Public Sub [@out_" & nm & "](ByVal [@p] As LongPtr, ByRef [@r] As " & ty & ", ByVal [@f] As Long)" & vbLf & used & outs & "End Sub" & vbLf
End Sub

' The same for a member of a record: M.Text with "(...) As Type".
Private Sub MapMember(ByVal L As Long, ByVal Desc As Long, ByRef M As Mapped)
    Dim t As Long, k As Long, dims As String, tl As TypeLibrary
    Set tl = mLib(L)
    Do While tl.DescVt(Desc) = VT_CARRAY
        For k = 0 To tl.DescDims(Desc) - 1
            If dims <> "" Then dims = dims & ", "
            dims = dims & tl.DescLower(Desc, k) & " To " & (tl.DescLower(Desc, k) + tl.DescCount(Desc, k) - 1)
        Next
        Desc = tl.DescInner(Desc)
        If tl.DescVt(Desc) = VT_CARRAY Then M.Kind = MK_NONE: Exit Sub
    Loop
    If tl.DescVt(Desc) = VT_PTR Then
        MapDesc L, Desc, M
        If M.Kind = MK_OBJECT And M.Level = 0 Then
            If M.Own = "" Then M.Text = ClassText(L, Desc, M.Text)
        Else
            M.Kind = MK_NUMBER: M.Text = "LongPtr": M.Level = 0: M.Own = "": M.Rich = False
        End If
    Else
        If tl.DescVt(Desc) = VT_USERDEFINED Then
            t = Locate(L, tl.DescRef(Desc))
            If t >= 0 Then If mType(t).Kind = TKIND_UNION Then M.Kind = MK_NONE: Exit Sub
        End If
        MapDesc L, Desc, M
        If M.Level > 0 Then M.Kind = MK_NUMBER: M.Text = "LongPtr"
        If M.Kind = MK_WIDE Or M.Kind = MK_NARROW Then M.Kind = MK_NUMBER: M.Text = "LongPtr"
    End If
    M.Dims = dims
    If M.Kind = MK_ARRAY And dims <> "" Then M.Kind = MK_NONE
End Sub

' ---------------------------------------------------------------- what is written

' Writes the modules for the names gathered.
Public Sub Generate()
    Dim i As Long, t As Long, k As Long, shown As Long
    shown = mLibCount
    If HasHosts Then AddName "WithEvents"
    For k = 0 To shown - 1
        If mLibShown(k) Then
            ' (the Types have their names before any constant)
            For i = 0 To mLib(k).TypeCount - 1
                If mType(mLibFirst(k) + i).Kind = TKIND_RECORD Then If IsFirst(k, mType(mLibFirst(k) + i).Name) Then t = 0
            Next
            For i = 0 To mLib(k).TypeCount - 1
                t = mLibFirst(k) + i
                Select Case mType(t).Kind
                Case TKIND_ENUM: WriteEnum t
                Case TKIND_MODULE: WriteModule t
                Case TKIND_UNION
                Case TKIND_ALIAS: If IsNamed(mType(t).Name) Then WriteAlias t
                Case TKIND_RECORD: If IsNamed(mType(t).Name) Then If RecordKind(t) <> RK_NONE Then Want t
                Case Else: If IsNamed(mType(t).Name) Then Want t
                End Select
            Next
        End If
    Next
    For k = 0 To shown - 1
        If mLibShown(k) Then
            For i = 0 To mLib(k).TypeCount - 1
                t = mLibFirst(k) + i
                If mFaces <> "" Then If InStr(mFaces, " " & LCase$(mType(t).Name) & " ") > 0 Then WriteFace t
                If mType(t).Kind = TKIND_COCLASS Then If (mType(t).Flags And (FLAG_APPOBJECT Or FLAG_PREDECLARED)) <> 0 Then WriteApp t
            Next
        End If
    Next
    If HasHosts Then GenerateHosts shown
    If mOwn >= 0 Then GenerateOwn
    k = 0
    Do While k < mQueued
        t = mQueue(k)
        If mType(t).Kind = TKIND_RECORD Then WriteRecord t Else WriteClass t
        k = k + 1
    Loop
    For k = 0 To mLibCount - 1
        If mLibText(k).Length > 0 Then AddOut "", mLibText(k).ToText(), -1, k
    Next
    For k = 1 To mAgain.Count
        AddOut "#" & k, mAgain(k), -1, mAgainLib(k)
    Next
    For k = 1 To mApps.Count
        AddOut "@" & k, mApps(k), -1, mAppLib(k)
    Next
End Sub

' What forms and programs see of the ActiveX controls that the program names, in the first Shown libraries.
Private Sub GenerateHosts(ByVal Shown As Long)
    Dim k As Long, i As Long, t As Long, p() As String, found As Boolean
    For k = 0 To Shown - 1
        If mLibHosts(k) Then
            For i = 0 To mLib(k).TypeCount - 1
                t = mLibFirst(k) + i
                If IsHosted(t) Then If IsNamed(mType(t).Name) Then WriteHost t
            Next
        End If
    Next
    ' (a form with a control that is not found can still be shown to compile: the control gives an error when the form is loaded)
    p = Split(mFar, "|")
    For i = 0 To UBound(p)
        If InStr(p(i), ".") > 1 Then
            found = False
            For k = 0 To mOutCount - 1
                If mOutHost(k) Then
                    If mOutLib(k) < 0 Then
                        If LCase$(mOutName(k)) = COM_MARK & Replace(p(i), ".", COM_MARK) & "@" Then found = True
                    ElseIf LCase$(mLib(mOutLib(k)).LibName & "." & mType(mOutType(k)).Name) = p(i) Or _
                        LCase$(mLib(mOutLib(k)).LibName & "ctl." & mType(mOutType(k)).Name) = p(i) Then
                        found = True
                    End If
                End If
            Next
            If Not found Then WriteStub p(i)
        End If
    Next
End Sub

' The control "library.class", of which nothing is known.
Private Sub WriteStub(ByVal Class As String)
    Dim k As Long
    k = InStr(Class, ".")
    AddOut "", "Inherits [~HostControl]" & vbLf & "Friend Function [@about]() As String" & vbLf & "[@about] = ""||" & Class & """" & vbLf & "End Function" & vbLf, -1, -1
    mOutName(mOutCount - 1) = COM_MARK & Left$(Class, k - 1) & COM_MARK & Mid$(Class, k + 1) & "@"
    mOutHost(mOutCount - 1) = True
End Sub

' The class for the control T on a form: what every control there has (std-lib's HostControl), T's members, whose calls go to the object that
' it holds, and T's events, of which it gets those that the program may have handlers for and hands them on.
Private Sub WriteHost(ByVal T As Long)
    Dim tb As TextBuilder, all As TextBuilder, s As String, w As Variant, d As Long
    Set tb = New TextBuilder
    Set all = New TextBuilder
    Want T
    d = DefaultOf(T, False)
    mSkip = EXTENDER_NAMES
    WriteAllMembers tb, T
    mSkip = ""
    s = tb.ToText()
    If d >= 0 Then s = Replace(s, "ObjPtr(Me)", "[@face](" & IidText(mType(d).Guid) & ")")
    all.Append "Inherits [~HostControl]" & vbLf
    For Each w In Array("Default", "Cancel", "Align")
        If InStr(1, s, " [" & w & "](", vbTextCompare) > 0 Then all.Append "Hides " & w & vbLf
    Next
    Set mForward = New TextBuilder
    Set tb = New TextBuilder
    If WriteEvents(tb, T) <> "" And mForward.Length > 0 Then
        all.Append "Private WithEvents [@e] As " & Marked(T) & vbLf & tb.ToText() & mForward.ToText()
        all.Append "Friend Sub [@join](ByVal [@o] As Object)" & vbLf & "Set [@e] = [@o]" & vbLf & "End Sub" & vbLf
    End If
    Set mForward = Nothing
    all.Append "Friend Function [@about]() As String" & vbLf & "[@about] = """ & mType(T).Guid & "|" & mLibFile(mTypeLib(T)) & "|" & _
        mLib(mTypeLib(T)).LibName & "." & mType(T).Name & LicenseOf(T) & """" & vbLf & "End Function" & vbLf & s
    s = BindablesOf(d)
    If s <> "" Then all.Append "Friend Function [@binds]() As String" & vbLf & "[@binds] = """ & s & """" & vbLf & "End Function" & vbLf
    AddOut mType(T).Name & "@", all.ToText(), T, mTypeLib(T)
    mOutHost(mOutCount - 1) = True
End Sub

' "|" and the license key that the program gives when it makes the control T; "": T needs none, or this PC has none.
Private Function LicenseOf(ByVal T As Long) As String
    Dim path As String, name As String, s As String, k As Long
    If (mType(T).Flags And 4) = 0 Or mLibKind(mTypeLib(T)) = 32 Then Exit Function                        ' TYPEFLAG_FLICENSED
    path = mLib(mTypeLib(T)).FullName
    name = mLib(mTypeLib(T)).LibName
    k = InStrRev(path, ".")
    If k = 0 Then k = Len(path) + 1
    Dim server As ComServer
    Set server = New ComServer
    s = server.KeyIn(Left$(path, k - 1) & ".vbl", name)
    If s = "" Then s = RegistryText("Licenses\" & server.LicenseId(name))
    If s = "" Then s = LicenseKeyOf("{" & mType(T).Guid & "}")
    If s <> "" Then LicenseOf = "|" & Replace(s, """", """""") Else _
        Problems = Problems & "ubec: warning: the license of the control " & name & "." & mType(T).Name & " was not found on this PC: the program can make it only where it has a license" & vbLf
End Function

' The properties of interface T that can show a field of a record, the default one first: "name|name|".
Private Function BindablesOf(ByVal T As Long) As String
    Dim f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long
    If T < 0 Then Exit Function
    mLib(mTypeLib(T)).ReadParts T - mLibFirst(mTypeLib(T)), mType(T), f, p, v
    For i = 0 To mType(T).FuncCount - 1
        If f(i).Invoke = 2 Then OneBindable f(i).Name, f(i).Flags, BindablesOf
    Next
    For i = 0 To mType(T).VarCount - 1
        If v(i).Kind = 3 Then OneBindable v(i).Name, v(i).Flags, BindablesOf
    Next
End Function

' (FUNCFLAG_FBINDABLE is 4, FUNCFLAG_FDEFAULTBIND &H20.)
Private Sub OneBindable(ByVal Name As String, ByVal Flags As Long, ByRef Names As String)
    If (Flags And 4) = 0 Or InStr(1, "|" & Names, "|" & Name & "|", vbTextCompare) > 0 Then Exit Sub
    If (Flags And &H20) <> 0 Then Names = Name & "|" & Names Else Names = Names & Name & "|"
End Sub

' ---------------------------------------------------------------- what the controls call by name in the program: through Extender and Parent, or in objects it gives them

' The members of the library's classes that the program must keep for that, "name|name|". Known: what any control may ask.
' A library that UBE made says what it asks (Driver.AsksText). In another one the names are looked for as texts of the file: who calls by name has them there.
Public Function HostAsks(ByVal Known As String) As String
    Dim i As Long, done As String, p() As String, s As String
    For i = 0 To mOutCount - 1
        If mOutHost(i) And mOutLib(i) >= 0 Then
            If InStr(done, "|" & mOutLib(i) & "|") = 0 Then
                done = done & "|" & mOutLib(i) & "|"
                HostAsks = HostAsks & AsksOf(mLib(mOutLib(i)).FullName, Known)
            End If
        End If
    Next
    ' controls that only Controls.Add names
    p = Split(mTexts, "|")
    For i = 0 To UBound(p) - 1
        s = ControlFile(p(i))
        If s <> "" Then HostAsks = HostAsks & AsksOf(s, Known)
    Next
End Function

' The file of the control ProgID that no form of the program has: as registered on this system, or beside the project. "": it is not here.
Public Function ControlFile(ByVal ProgID As String) As String
    Dim s As String, id As String, place As String, ways As Variant, w As Variant
    If InStr(ProgID, ".") = 0 Then Exit Function
    id = RegistryText(ProgID & "\CLSID")
    If id <> "" Then s = RegistryText("CLSID\" & id & "\InprocServer32")
    If Left$(s, 1) = """" Then s = Mid$(s, 2, InStr(2, s & """", """") - 2)
    place = Folder & PathSeparator() & Left$(ProgID, InStr(ProgID, ".") - 1)
    ways = Array(s, place & ".ocx", place & ".dll", place & ".so")
    For Each w In ways
        If w <> "" Then
            If FileExists(CStr(w)) Then ControlFile = CStr(w): Exit Function
        End If
    Next
End Function

Private Function AsksOf(ByVal Path As String, ByVal Known As String) As String
    Dim b() As Byte, n As Long, i As Long, k As Long, c As Long, w As String, mark As String, wide As Boolean
    n = ReadBytesFile(Path, b)
    mark = ASKS_MARK
    i = 1
    Do While i < n - 1
        If b(i + 1) <> 0 Or Not IsNamePart(b(i)) Then
            i = i + 1
        Else
            wide = False
            If i > 1 Then If b(i - 1) = 0 Then wide = IsNamePart(b(i - 2))
            k = i
            Do While k < n - 1
                If b(k + 1) <> 0 Or Not IsNamePart(b(k)) Then Exit Do
                k = k + 2
            Loop
            If Not wide And k - i <= 40 Then
                w = ""
                For c = i To k - 2 Step 2
                    w = w & Chr$(b(c))
                Next
                If w = mark And k < n - 1 Then
                    ' "UbeAsksByName|name|name|", 0
                    w = ""
                    Do While k < n - 1
                        c = b(k) + 256& * b(k + 1)
                        If c = 0 Then Exit Do
                        w = w & ChrW$(IIf(c > 32767, c - 65536, c))
                        k = k + 2
                    Loop
                    AsksOf = Mid$(w, 2) & "parent|"                 ' (Carrier.ContainerName)
                    If InStr(w, "|*|") > 0 Then AsksOf = Known
                    Exit Function
                End If
                w = "|" & LCase$(w) & "|"
                If InStr("|" & Known, w) > 0 Then If InStr("|" & AsksOf, w) = 0 Then AsksOf = AsksOf & Mid$(w, 2)
            End If
            i = k
        End If
    Loop
End Function

Private Function IsNamePart(ByVal Code As Long) As Boolean
    IsNamePart = (Code >= 97 And Code <= 122) Or (Code >= 65 And Code <= 90) Or (Code >= 48 And Code <= 57) Or Code = 95
End Function

' The component's own library: of every class the functions for others and a class that calls an object of others, and what ComServer wrote.
Private Sub GenerateOwn()
    Dim i As Long, t As Long, k As Long
    mAll = True
    For i = 0 To mLib(mOwn).TypeCount - 1
        t = mLibFirst(mOwn) + i
        If mType(t).Kind = TKIND_COCLASS Then
            WriteFace t
            mOutIds(mFaceAt) = mOutIds(mFaceAt) & " " & k
            k = k + 1
            WriteClass t
        ElseIf mType(t).Kind = TKIND_RECORD Then
            If RecordKind(t) = RK_RICH Then WriteTurners t
        ElseIf mType(t).Kind = TKIND_DISPATCH And Left$(mType(t).Name, 2) = "__" Then
            WriteClass t
        End If
    Next
    mAll = False
    For i = 0 To mServer.TextCount - 1
        AddOut mServer.TextName(i), mServer.TextOf(i), -1, mOwn
        mOutClass(mOutCount - 1) = mServer.TextClass(i)
    Next
End Sub

Private Sub AddOut(ByVal Name As String, ByVal Text As String, ByVal T As Long, ByVal L As Long)
    If mOutCount > UBound(mOutName) Then
        ReDim Preserve mOutName(0 To mOutCount * 2): ReDim Preserve mOutText(0 To mOutCount * 2)
        ReDim Preserve mOutType(0 To mOutCount * 2): ReDim Preserve mOutLib(0 To mOutCount * 2)
        ReDim Preserve mOutIds(0 To mOutCount * 2): ReDim Preserve mOutClass(0 To mOutCount * 2)
        ReDim Preserve mOutHost(0 To mOutCount * 2)
    End If
    If L >= 0 Then mOutName(mOutCount) = COM_MARK & MarkOf(L) & COM_MARK & Name
    mOutText(mOutCount) = Text
    mOutType(mOutCount) = T
    mOutLib(mOutCount) = L
    mOutCount = mOutCount + 1
End Sub

' The libraries of ActiveX EXEs that the program uses.
Public Property Get UsedPrograms() As Long
    Dim k As Long
    For k = 0 To mLibCount - 1
        If IsProgram(k) Then UsedPrograms = UsedPrograms + 1
    Next
End Property

Public Function UsedProgram(ByVal I As Long, ByRef Bytes() As Byte) As Long
    Dim k As Long, n As Long
    For k = 0 To mLibCount - 1
        If IsProgram(k) Then
            If n = I Then UsedProgram = mLib(k).ToBytes(Bytes): Exit Function
            n = n + 1
        End If
    Next
End Function

Private Function IsProgram(ByVal K As Long) As Boolean
    If k <> mOwn Then IsProgram = (LCase$(Right$(mLibFile(k), 4)) = ".exe")
End Function

Public Property Get Count() As Long
    Count = mOutCount
End Property

Public Property Get ModuleText(ByVal i As Long) As String
    ModuleText = mOutText(i)
End Property

' Module i, empty but for what it is.
Public Function NewModule(ByVal i As Long) As SourceModule
    Dim m As SourceModule, t As Long, d As Long, flags As Long
    Set m = New SourceModule
    m.ModuleName = mOutName(i)
    If mOutLib(i) < 0 Then
        m.FileName = "(control)"
        m.SymbolName = "com~" & Mid$(mOutName(i), 2)
        m.IsLibrary = True
        m.IsClass = True
        m.ComKind = 5
        m.ComUnknown = True
        m.ComShown = True
        m.NotCreatable = True
        d = InStr(2, mOutName(i), COM_MARK)
        m.ComLib = LCase$(Mid$(mOutName(i), 2, d - 2))
        m.ComName = LCase$(Mid$(mOutName(i), d + 1, Len(mOutName(i)) - d - 1))
        Set NewModule = m
        Exit Function
    End If
    m.FileName = mLib(mOutLib(i)).LibName & " (type library)"
    m.SymbolName = "com~" & Mid$(mOutName(i), 2)
    m.IsLibrary = True
    m.ComKind = 1
    m.ComLib = LCase$(MarkOf(mOutLib(i)))
    m.ComShown = mLibShown(mOutLib(i))
    m.ComOwn = (mOutLib(i) = mOwn)
    m.ComHosts = mLibHosts(mOutLib(i))
    m.ComNamed = mLibRef(mOutLib(i))
    m.ComFile = mLibFile(mOutLib(i))
    If m.ComOwn Then
        m.ComName = LCase$(Mid$(mOutName(i), 4))
        m.ComRoot = (m.ComName = "(server)")
        If mOutClass(i) Then m.IsClass = True: m.ComKind = 4
    End If
    t = mOutType(i)
    If t >= 0 Then
        m.IsClass = True
        m.ComKind = 2
        m.ComName = LCase$(mType(t).Name)
        If mOutHost(i) Then
            m.ComKind = 5
            m.ComClsid = mType(t).Guid
            m.NotCreatable = True
            Set NewModule = m
            Exit Function
        End If
        m.ComHosted = IsHosted(t)
        d = DefaultOf(t, False)
        If d >= 0 Then m.ComIid = mType(d).Guid
        m.NotCreatable = True
        m.ComLibId = mLib(mOutLib(i)).LibGuid
        m.ComVersion = mLib(mOutLib(i)).Major * 65536 + mLib(mOutLib(i)).Minor
        If Right$(mOutName(i), 1) = "!" Then
            m.ComKind = 3
            m.ComName = m.ComName & "!"
            m.ComSlots = Val(Split(Replace(mOutIds(i), "D", " "), " ")(0))      ' ("12D 1" would be a number with an exponent)
            If InStr(mOutIds(i), "D") = 0 Then m.ComVersion = 0
            If m.ComOwn Then m.ComPlace = Val(Mid$(mOutIds(i), InStr(mOutIds(i), " ") + 1)): m.ComSource = mServer.SourceGuid(m.ComPlace)
            Set NewModule = m
            Exit Function
        End If
        If mType(t).Kind = TKIND_COCLASS And (mType(t).Flags And FLAG_CREATE) <> 0 Then
            m.NotCreatable = False
            m.ComClsid = mType(t).Guid
        End If
        If mOutIds(i) <> "" Then
            m.ComEventIds = mOutIds(i)
            m.ComSource = mType(DefaultOf(t, True)).Guid
        End If
    End If
    Set NewModule = m
End Function

' The interface an object of type T has: of a class the default one (Source: the default one for its events); -1: none.
Private Function DefaultOf(ByVal T As Long, ByVal Source As Boolean) As Long
    Dim i As Long, ref As Long, flags As Long, first As Long
    DefaultOf = T
    If mType(T).Kind <> TKIND_COCLASS Then Exit Function
    first = -1
    For i = 0 To mType(T).ImplCount - 1
        mLib(mTypeLib(T)).ReadImpl mType(T), i, ref, flags
        If ((flags And 2) <> 0) = Source Then
            If (flags And 1) <> 0 Then first = ref: Exit For
            If first = -1 Then first = ref
        End If
    Next
    DefaultOf = Locate(mTypeLib(T), first)
End Function

Private Sub WriteEnum(ByVal T As Long)
    Dim f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long, body As String, L As Long, again As Boolean
    L = mTypeLib(T)
    mLib(L).ReadParts T - mLibFirst(L), mType(T), f, p, v
    For i = 0 To mType(T).VarCount - 1
        If v(i).Kind = VAR_CONST And v(i).Name <> "" Then
            If IsNamed(v(i).Name) Then
                If Not IsFirst(L, v(i).Name) Then again = True
                body = body & "[" & v(i).Name & "] = " & LongText(v(i).Value.Low) & vbLf
            End If
        End If
    Next
    If body = "" And Not IsNamed(mType(T).Name) Then Exit Sub
    ' (an Enum has a member at least)
    If body = "" Then body = "[@" & mType(T).Name & "] = 0" & vbLf
    body = "Public Enum [" & mType(T).Name & "]" & vbLf & body & "End Enum" & vbLf
    ' one that has a name of an earlier one goes into a module of its own, which is looked into later
    If again Then mAgain.Add body: mAgainLib.Add L Else mLibText(L).Append body
End Sub

' A name for another type: an object's, a record's, or a number's.
Private Sub WriteAlias(ByVal T As Long)
    Dim M As Mapped, L As Long
    L = mTypeLib(T)
    MapDesc L, mType(T).Base, M
    If M.Kind = MK_NUMBER And M.Text = "Long" And M.Level = 0 Then
        mLibText(L).Append "Public Enum [" & mType(T).Name & "]" & vbLf & "[@" & mType(T).Name & "] = 0" & vbLf & "End Enum" & vbLf
    End If
End Sub

Private Sub WriteRecord(ByVal T As Long)
    Dim f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long, body As String, L As Long, M As Mapped
    L = mTypeLib(T)
    mLib(L).ReadParts T - mLibFirst(L), mType(T), f, p, v
    For i = 0 To mType(T).VarCount - 1
        MapMember L, v(i).Desc, M
        body = body & "[" & v(i).Name & "]" & IIf(M.Dims <> "", "(" & M.Dims & ")", IIf(M.Kind = MK_ARRAY, "()", "")) & " As " & M.Text & vbLf
    Next
    mLibText(L).Append "Public Type [" & mType(T).Name & "]" & vbLf & body & "End Type" & vbLf
    If mRecord(T) = RK_RICH Then WriteTurners T
End Sub

' The constants and functions of a module of the library.
Private Sub WriteModule(ByVal T As Long)
    Dim f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long, L As Long, s As String, ty As String
    L = mTypeLib(T)
    mLib(L).ReadParts T - mLibFirst(L), mType(T), f, p, v
    For i = 0 To mType(T).VarCount - 1
        If v(i).Kind = VAR_CONST Then
            If IsNamed(v(i).Name) Then
                s = ConstText(v(i).Value, ty)
                If s <> "" Then If IsFirst(L, v(i).Name) Then mLibText(L).Append "Public Const [" & v(i).Name & "] As " & ty & " = " & s & vbLf
            End If
        End If
    Next
    For i = 0 To mType(T).FuncCount - 1
        If IsNamed(f(i).Name) Then WriteDeclare T, f(i), p
    Next
End Sub

Private Sub WriteDeclare(ByVal T As Long, ByRef F As TlbFunc, ByRef P() As TlbParam)
    Dim L As Long, M As Mapped, list As String, k As Long, wide As Boolean, ret As String, entry As String, one As String, late As Boolean, x As Long
    L = mTypeLib(T)
    MapDesc L, F.Result, M
    If mLib(L).DescVt(F.Result) <> VT_VOID Then
        If M.Kind = MK_NONE Or M.Level > 0 Or M.Kind = MK_RECORD Or M.Kind = MK_VARIANT Or M.Kind = MK_ARRAY Then Exit Sub
        If M.Kind = MK_WIDE Or M.Kind = MK_NARROW Then M.Text = "LongPtr"
        ret = " As " & M.Text
    End If
    For k = 0 To F.ParamCount - 1
        x = F.First + k
        MapDesc L, P(x).Desc, M
        If M.Kind = MK_NONE Then Exit Sub
        If M.Kind = MK_WIDE Or M.Kind = MK_TEXT Then wide = True
        one = "ByRef "
        If M.Level = 0 And M.Kind <> MK_ARRAY And M.Kind <> MK_RECORD Then one = "ByVal "
        If (P(x).Flags And (OPT_PARAM Or PARAMFLAG_HASDEFAULT)) <> 0 Then late = True
        If late Then one = "Optional " & one
        one = one & ParamName(P(x).Name, k, F.Name) & IIf(M.Kind = MK_ARRAY, "()", "") & " As " & M.Text & DefaultText(P(x), M)
        If list <> "" Then list = list & ", "
        list = list & one
    Next
    entry = F.Entry
    If F.Ordinal >= 0 Then entry = "#" & F.Ordinal
    If entry = "" Then entry = F.Name
    If Not IsFirst(L, F.Name) Then Exit Sub
    mLibText(L).Append "Public Declare " & IIf(wide, "Unicode ", "") & IIf(ret = "", "Sub [", "Function [") & F.Name & "] Lib """ & mType(T).DllName & _
        """ Alias """ & entry & """ (" & list & ")" & ret & vbLf
End Sub

Private Function ParamName(ByVal Name As String, ByVal Index As Long, ByVal Owner As String) As String
    If Name = "" Then Name = "@p" & Index
    If LCase$(Name) = LCase$(Owner) Then Name = Name & "_"
    ParamName = "[" & Name & "]"
End Function

' The events of class T: of its default interface for them, when that is one an object calls by number. Gives their numbers.
Private Function WriteEvents(ByVal Tb As TextBuilder, ByVal T As Long) As String
    Dim f() As TlbFunc, p() As TlbParam, v() As TlbVar, s As Long, L As Long, i As Long, k As Long, x As Long, list As String, one As String
    Dim ids As String, M As Mapped, seen As String, fits As Boolean, args As String
    If mType(T).Kind <> TKIND_COCLASS Then Exit Function
    s = DefaultOf(T, True)
    If s < 0 Then Exit Function
    If mType(s).Kind <> TKIND_DISPATCH Or (mType(s).Flags And TYPEFLAG_DUAL) <> 0 Then Exit Function
    L = mTypeLib(s)
    mLib(L).ReadParts s - mLibFirst(L), mType(s), f, p, v
    seen = "|"
    For i = 0 To mType(s).FuncCount - 1
        list = "": args = ""
        fits = True
        For k = 0 To f(i).ParamCount - 1
            x = f(i).First + k
            MapDesc L, p(x).Desc, M
            Select Case M.Kind
            Case MK_NONE, MK_RECORD, MK_WIDE, MK_NARROW: fits = False
            End Select
            one = "ByRef "
            If M.Level = 0 And M.Kind <> MK_ARRAY Then one = "ByVal "
            If list <> "" Then list = list & ", ": args = args & ", "
            list = list & one & ParamName(p(x).Name, k, "") & IIf(M.Kind = MK_ARRAY, "()", "") & " As " & M.Text
            args = args & ParamName(p(x).Name, k, "")
        Next
        If fits Then
            If IsNew(seen, f(i).Name, 1) Then
                ids = ids & f(i).MemId & " "
                If mForward Is Nothing Then
                    Tb.Append "Public Event [" & f(i).Name & "](" & list & ")" & vbLf
                ElseIf (Whole Or HasName("_:" & LCase$(f(i).Name))) And InStr(EXTENDER_EVENTS, "|" & LCase$(f(i).Name) & "|") = 0 Then
                    Tb.Append "Public Event [" & f(i).Name & "](" & list & ")" & vbLf
                    mForward.Append "Private Sub [@e_" & f(i).Name & "](" & list & ")" & vbLf & "RaiseEvent [" & f(i).Name & "](" & args & ")" & vbLf & "End Sub" & vbLf
                End If
            End If
        End If
    Next
    WriteEvents = ids
End Function

' Class T has an object that a program need not make (one per thread): its name, and for an application object also the names of its
' members alone. They are the members themselves again, in a standard module.
Private Sub WriteApp(ByVal T As Long)
    Dim tb As TextBuilder, s As String
    If (mType(T).Flags And FLAG_CREATE) = 0 Then Exit Sub
    Set tb = New TextBuilder
    If (mType(T).Flags And FLAG_APPOBJECT) <> 0 Then WriteAllMembers tb, T
    If tb.Length = 0 And Not IsNamed(mType(T).Name) Then Exit Sub
    Want T
    mApps.Add "Public PerThread [" & mType(T).Name & "] As New " & Marked(T) & vbLf: mAppLib.Add mTypeLib(T)
    If tb.Length = 0 Then Exit Sub
    s = Replace(tb.ToText(), "ObjPtr(Me)", "ObjPtr(" & Marked(T) & ")")
    mApps.Add s: mAppLib.Add mTypeLib(T)
End Sub

Private Sub WriteClass(ByVal T As Long)
    Dim ids As String, tb As TextBuilder
    Set tb = New TextBuilder
    WriteAllMembers tb, T
    If mTypeLib(T) <> mOwn And IsNamed("WithEvents") Then ids = WriteEvents(tb, T)
    AddOut mType(T).Name, tb.ToText(), T, mTypeLib(T)
    mOutIds(mOutCount - 1) = ids
End Sub

' What a class of the program implements when it has Implements T: a class with T's members, which the compiler checks it against, and in
' a standard module the functions that COM calls: each turns its arguments into UBE's and calls the member. They are named by their place
' in the interface's table.
Private Sub WriteFace(ByVal T As Long)
    Dim cur As Long, tb As TextBuilder, steps As Long, mark As String, f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long
    cur = DefaultOf(T, False)
    If cur < 0 Then Exit Sub
    If mType(cur).Kind <> TKIND_INTERFACE And (mType(cur).Kind <> TKIND_DISPATCH Or (mType(cur).Flags And TYPEFLAG_DUAL) = 0) Then Exit Sub
    Set mFace = New TextBuilder
    Set tb = New TextBuilder
    mFaceName = "[" & COM_MARK & MarkOf(mTypeLib(T)) & COM_MARK & mType(T).Name & "!]"
    If mTypeLib(T) = mOwn Then mFaceName = "[" & COM_MARK & OWN_LIB & COM_MARK & mType(T).Name & "]"
    mSlots = 3
    WriteAllMembers tb, T
    Do While cur >= 0 And steps < 100
        If mType(cur).Guid = IDISPATCH_ID Then mark = "D": If mSlots < 7 Then mSlots = 7
        If mType(cur).Guid = IDISPATCH_ID Or mType(cur).Guid = IUNKNOWN_ID Then Exit Do
        mLib(mTypeLib(cur)).ReadParts cur - mLibFirst(mTypeLib(cur)), mType(cur), f, p, v
        For i = 0 To mType(cur).FuncCount - 1
            If SlotNumber(cur, f(i)) >= mSlots Then mSlots = SlotNumber(cur, f(i)) + 1
        Next
        cur = Locate(mTypeLib(cur), mType(cur).Base)
        steps = steps + 1
    Loop
    AddOut mType(T).Name & "!", tb.ToText(), T, mTypeLib(T)
    mOutIds(mOutCount - 1) = mSlots & mark
    mFaceAt = mOutCount - 1
    If mFace.Length > 0 Then AddOut mType(T).Name & "!@", mFace.ToText(), -1, mTypeLib(T)
    Set mFace = Nothing
End Sub

Private Function SlotNumber(ByVal T As Long, ByRef F As TlbFunc) As Long
    SlotNumber = F.Vft \ IIf(mLib(mTypeLib(T)).System = 3, 8, 4)
End Function

' The function for COM of member F, with what WriteBody gets.
Private Sub WriteThunk(ByVal T As Long, ByRef F As TlbFunc, ByRef P() As TlbParam, ByRef Ms() As Mapped, ByRef Pn() As Long, ByVal N As Long, _
    ByVal Ret As Long, ByRef Res As Mapped, ByVal Gives As Boolean, ByVal Status As Boolean, ByVal IdText As String, ByVal Invoke As Long)
    Dim k As Long, j As Long, raw As String, pre As String, back As String, list As String, a As String, v As String, own As String, call_ As String
    Dim out As Boolean, fresh As String, part As String, ty As String, seen As Boolean
    own = "[@m" & SlotNumber(T, F) & "]"
    For k = 0 To F.ParamCount - 1
        a = "[@a" & k & "]": v = "[@v" & k & "]"
        If Ms(k).Size = -1 Then v = "[@rest" & k & "]"
        ty = "LongPtr"
        seen = False
        For j = 1 To N
            If Pn(j) = k Then seen = True
        Next
        If seen Then
            out = Ms(k).Level > 0 And (P(F.First + k).Flags And OUT_PARAM) <> 0
            If Ms(k).Level > 0 And (P(F.First + k).Flags And (IN_PARAM Or OUT_PARAM)) = 0 Then out = True
            ' (what the caller only wants written is not read)
            fresh = IIf((P(F.First + k).Flags And (IN_PARAM Or OUT_PARAM)) = OUT_PARAM, "1", "0")
            part = "If " & a & " <> 0 Then "
            Select Case Ms(k).Kind
            Case MK_NUMBER, MK_FLOAT, MK_CURRENCY
                If Ms(k).Level = 0 Then
                    ty = Ms(k).Text: v = a
                Else
                    pre = pre & "Dim " & v & " As " & Ms(k).Text & vbLf & part & "MemCopy VarPtr(" & v & "), " & a & ", " & SizeOf(Ms(k)) & vbLf
                    If out Then back = back & part & "MemCopy " & a & ", VarPtr(" & v & "), " & SizeOf(Ms(k)) & vbLf
                End If
            Case MK_DECIMAL, MK_RECORD
                pre = pre & "Dim " & v & " As " & Ms(k).Text & vbLf
                If Ms(k).Rich Then
                    If fresh = "0" Then pre = pre & part & Turner("@in_", Ms(k)) & " " & a & ", " & v & vbLf
                    If out Then back = back & part & Turner("@out_", Ms(k)) & " " & a & ", " & v & ", " & fresh & vbLf
                ElseIf Ms(k).Level = 0 And (Ms(k).Size = 1 Or Ms(k).Size = 2 Or Ms(k).Size = 4 Or Ms(k).Size = 8) Then
                    pre = pre & "MemCopy VarPtr(" & v & "), VarPtr(" & a & "), " & SizeOf(Ms(k)) & vbLf
                Else
                    pre = pre & part & "MemCopy VarPtr(" & v & "), " & a & ", " & SizeOf(Ms(k)) & vbLf
                    If Ms(k).Kind = MK_DECIMAL Then pre = pre & "MemInteger(VarPtr(" & v & ")) = 0" & vbLf
                    If out Then back = back & part & "MemCopy " & a & ", VarPtr(" & v & "), " & SizeOf(Ms(k)) & vbLf
                End If
            Case MK_TEXT
                pre = pre & "Dim " & v & " As String" & vbLf
                If Ms(k).Level = 0 Then
                    pre = pre & v & " = ComText(" & a & ")" & vbLf
                Else
                    If fresh = "0" Then pre = pre & part & v & " = ComText(MemLongLong(" & a & "))" & vbLf
                    If out Then back = back & part & "ComTextBack " & a & ", StrPtr(" & v & "), " & fresh & vbLf
                End If
            Case MK_WIDE, MK_NARROW
                pre = pre & "Dim " & v & " As String" & vbLf & v & " = " & IIf(Ms(k).Kind = MK_WIDE, "ComWide(", "ComNarrow(") & a & ")" & vbLf
            Case MK_VARIANT
                pre = pre & "Dim " & v & " As Variant" & vbLf
                If fresh = "0" Then pre = pre & part & "ComVariant VarPtr(" & v & "), " & a & vbLf
                If out Then back = back & part & "ComVariantBack " & a & ", VarPtr(" & v & "), " & fresh & vbLf
            Case MK_OBJECT
                pre = pre & "Dim " & v & " As " & Ms(k).Text & vbLf
                If Ms(k).Own <> "" Then
                    If Ms(k).Level = 0 Then
                        pre = pre & "Set " & v & " = " & Taken(Ms(k), a) & vbLf
                    Else
                        If fresh = "0" Then pre = pre & part & "Set " & v & " = " & Taken(Ms(k), "MemLongLong(" & a & ")") & vbLf
                        If out Then back = back & Given(Ms(k), "[@g" & k & "]", v) & part & "ComObjectBack " & a & ", VarPtr([@g" & k & "]), " & fresh & vbLf
                    End If
                ElseIf Ms(k).Level = 0 Then
                    pre = pre & Taker(Ms(k)) & "VarPtr(" & v & "), " & a & vbLf
                Else
                    If fresh = "0" Then pre = pre & part & Taker(Ms(k)) & "VarPtr(" & v & "), MemLongLong(" & a & ")" & vbLf
                    If out Then back = back & part & "ComObjectBack " & a & ", VarPtr(" & v & "), " & fresh & vbLf
                End If
            Case MK_ARRAY
                pre = pre & "Dim " & v & "() As " & Ms(k).Text & vbLf
                If Ms(k).Level = 0 Then
                    pre = pre & ArrayIn(Ms(k), v, a)
                Else
                    If fresh = "0" Then pre = pre & part & ArrayIn(Ms(k), v, "MemLongLong(" & a & ")")
                    If out Then back = back & part & ArrayBack(Ms(k), a, v, fresh)
                End If
            End Select
            If Not (k = Pn(N) And (Invoke = 4 Or Invoke = 8)) Then
                If list <> "" Then list = list & ", "
                list = list & v
            End If
        ElseIf k <> Ret Then
            ty = "Long"                                        ' the number of a language
        End If
        raw = raw & ", ByVal " & a & " As " & ty
    Next
    call_ = "[@o].[" & F.Name & "]"
    If list <> "" Or Gives Then call_ = call_ & "(" & list & ")"
    If Invoke = 4 Or Invoke = 8 Then
        call_ = IIf(Ms(Pn(N)).Kind = MK_OBJECT Or Invoke = 8, "Set ", "") & call_ & " = " & IIf(ByValue(Ms(Pn(N))), "[@a", "[@v") & Pn(N) & "]" & vbLf
    ElseIf Not Gives Then
        If list <> "" Then call_ = "Call " & call_
        call_ = call_ & vbLf
    ElseIf Ret < 0 Then
        call_ = own & " = " & call_ & vbLf
    Else
        a = "[@a" & Ret & "]"
        Select Case Res.Kind
        Case MK_VARIANT: call_ = "ComGive " & a & ", " & call_ & vbLf
        Case MK_OBJECT
            call_ = "Dim [@r] As " & Res.Text & vbLf & "Set [@r] = " & call_ & vbLf
            If Res.Own = "" Then
                call_ = call_ & "ComObjectBack " & a & ", VarPtr([@r]), 1" & vbLf
            Else
                call_ = call_ & Given(Res, "[@g]", "[@r]") & "ComObjectBack " & a & ", VarPtr([@g]), 1" & vbLf
            End If
        Case MK_TEXT: call_ = "Dim [@r] As String" & vbLf & "[@r] = " & call_ & vbLf & "ComTextBack " & a & ", StrPtr([@r]), 1" & vbLf
        Case MK_ARRAY: call_ = "Dim [@r]() As " & Res.Text & vbLf & "[@r] = " & call_ & vbLf & ArrayBack(Res, a, "[@r]", "1")
        Case Else
            If Res.Rich Then
                call_ = "Dim [@r] As " & Res.Text & vbLf & "[@r] = " & call_ & vbLf & Turner("@out_", Res) & " " & a & ", [@r], 1" & vbLf
            Else
                call_ = "Dim [@r] As " & Res.Text & vbLf & "[@r] = " & call_ & vbLf & "MemCopy " & a & ", VarPtr([@r]), " & SizeOf(Res) & vbLf
            End If
        End Select
    End If
    ' (in a program with threads code of it comes in by Carry.EventComes, whoever starts it)
    a = "If ProjectCarried Then" & vbLf & "EventGone VarPtr([@u](0))" & vbLf & "End If" & vbLf
    mFace.Append "Public Function " & own & "(ByVal [@this] As LongPtr" & raw & ") As Long" & vbLf & "On Error GoTo [@failed]" & vbLf & "Dim [@o] As " & mFaceName & vbLf & _
        "If ProjectCarried Then" & vbLf & "Dim [@u](0 To EVENT_TOP) As LongLong" & vbLf & "EventComes VarPtr([@u](0)), 0" & vbLf & "End If" & vbLf & _
        "ComObject VarPtr([@o]), MemLongLong([@this] + 16)" & vbLf & pre & call_ & back & a & "Exit Function" & vbLf & "[@failed]:" & vbLf & _
        IIf(Status, own & " = ComTell(" & IdText & ")", "EventEnd 1") & vbLf & a & "End Function" & vbLf
End Sub

' The statement that puts the SAFEARRAY S into the array variable V, and the one that hands V out at the place P (SysCom.ComArrayBack).
Private Function ArrayIn(ByRef M As Mapped, ByVal V As String, ByVal S As String) As String
    If M.Own = "" Then ArrayIn = "ComArrayIn " & V & ", " & S & ", " & WordOfType(M) & vbLf Else ArrayIn = "[" & COM_MARK & MADE_LIB & COM_MARK & "@atake" & M.Own & "] " & V & ", " & S & vbLf
End Function

Private Function ArrayBack(ByRef M As Mapped, ByVal P As String, ByVal V As String, ByVal Fresh As String) As String
    If M.Own = "" Then
        ArrayBack = "ComArrayBack " & P & ", " & V & ", " & WordOfType(M) & ", " & Fresh & vbLf
    Else
        ArrayBack = "[" & COM_MARK & MADE_LIB & COM_MARK & "@agive" & M.Own & "] " & P & ", " & V & ", " & Fresh & vbLf
    End If
End Function

' What puts an object that comes in into a variable: one of a class of another library keeps the interface that came.
Private Function Taker(ByRef M As Mapped) As String
    Taker = IIf(M.Text = "Object" Or M.Own <> "", "ComObject ", "ComKeep ")
End Function

' An object of the component's own library that comes in as the pointer P, as an object of the program.
Private Function Taken(ByRef M As Mapped, ByVal P As String) As String
    Taken = "[" & COM_MARK & MADE_LIB & COM_MARK & "@take" & IIf(M.Own = "*", "", M.Own) & "](" & P & ")"
End Function

' The statements that put V, such an object, into the variable Room as others get it.
Private Function Given(ByRef M As Mapped, ByVal Room As String, ByVal V As String) As String
    If M.Own = "*" Then
        Given = "Dim " & Room & " As Object" & vbLf & "Set " & Room & " = " & V & vbLf
    Else
        Given = "Dim " & Room & " As [" & COM_MARK & MADE_LIB & COM_MARK & Mid$(M.Own, 2) & "]" & vbLf & _
            "Set " & Room & " = [" & COM_MARK & MADE_LIB & COM_MARK & "@give" & M.Own & "](" & V & ")" & vbLf
    End If
End Function

Private Function ByValue(ByRef M As Mapped) As Boolean
    ByValue = (M.Level = 0 And (M.Kind = MK_NUMBER Or M.Kind = MK_FLOAT Or M.Kind = MK_CURRENCY))
End Function

Private Function SizeOf(ByRef M As Mapped) As Long
    If M.Kind = MK_RECORD Then SizeOf = M.Size: Exit Function
    Select Case M.Text
    Case "Byte": SizeOf = 1
    Case "Integer", "Boolean": SizeOf = 2
    Case "Long", "Single": SizeOf = 4
    Case "Decimal": SizeOf = 16
    Case Else: SizeOf = 8
    End Select
End Function

Private Sub WriteAllMembers(ByVal Tb As TextBuilder, ByVal T As Long)
    Dim cur As Long, seen As String, dflt As String, steps As Long, vtable As Boolean, idText As String
    seen = "|"
    cur = DefaultOf(T, False)
    If cur >= 0 Then
        vtable = (mType(cur).Kind = TKIND_INTERFACE Or (mType(cur).Flags And TYPEFLAG_DUAL) <> 0)
        idText = IidText(mType(cur).Guid)
    End If
    Do While cur >= 0 And steps < 100
        If mType(cur).Guid = IDISPATCH_ID Or mType(cur).Guid = IUNKNOWN_ID Then Exit Do
        If mType(cur).Kind <> TKIND_INTERFACE And mType(cur).Kind <> TKIND_DISPATCH Then Exit Do
        WriteMembers tb, cur, vtable, idText, seen, dflt
        cur = Locate(mTypeLib(cur), mType(cur).Base)
        steps = steps + 1
    Loop
End Sub

' "&H...^, &H...^": the two halves of a GUID as the parameters of SysCom's procedures.
Private Function IidText(ByVal Guid As String) As String
    IidText = "&H" & GuidHalf(Guid, False) & "^, &H" & GuidHalf(Guid, True) & "^"
End Function

' The first or second 8 bytes of a GUID as one number in hexadecimal.
Public Function GuidHalf(ByVal Guid As String, ByVal Upper As Boolean) As String
    Dim s As String, i As Long
    If Not Upper Then GuidHalf = Mid$(Guid, 15, 4) & Mid$(Guid, 10, 4) & Left$(Guid, 8): Exit Function
    s = Mid$(Guid, 20, 4) & Mid$(Guid, 25, 12)
    For i = 15 To 1 Step -2
        GuidHalf = GuidHalf & Mid$(s, i, 2)
    Next
End Function

Private Sub WriteMembers(ByVal Tb As TextBuilder, ByVal T As Long, ByVal Vtable As Boolean, ByVal IdText As String, ByRef Seen As String, ByRef Dflt As String)
    Dim f() As TlbFunc, p() As TlbParam, v() As TlbVar, i As Long, L As Long, sets As String, wanted As Boolean
    L = mTypeLib(T)
    mLib(L).ReadParts T - mLibFirst(L), mType(T), f, p, v
    sets = "|"
    For i = 0 To mType(T).FuncCount - 1
        If f(i).Invoke = 8 Then sets = sets & LCase$(f(i).Name) & "|"
    Next
    For i = 0 To mType(T).FuncCount - 1
        wanted = IsNamed(f(i).Name)
        If (f(i).Flags And FLAG_RESTRICTED) <> 0 Then wanted = False
        If f(i).MemId = 0 And (Dflt = "" Or Dflt = LCase$(f(i).Name)) And f(i).Name <> "" Then wanted = True: Dflt = LCase$(f(i).Name)
        If f(i).MemId = -4 And f(i).Name <> "" Then wanted = True
        If wanted Then WriteFunc Tb, T, f(i), p, Vtable, IdText, Seen, InStr(sets, "|" & LCase$(f(i).Name) & "|") > 0
    Next
    For i = 0 To mType(T).VarCount - 1
        wanted = IsNamed(v(i).Name)
        If v(i).MemId = 0 And (Dflt = "" Or Dflt = LCase$(v(i).Name)) And v(i).Name <> "" Then wanted = True: Dflt = LCase$(v(i).Name)
        If wanted And v(i).Kind = 3 Then WriteProperty Tb, T, v(i), Seen
    Next
End Sub

' "|name kind|" is new in Seen.
Private Function IsNew(ByRef Seen As String, ByVal Name As String, ByVal Kind As Long) As Boolean
    Name = LCase$(Name)
    If mSkip <> "" Then If InStr(mSkip, "|" & Name & "|") > 0 Then Exit Function
    ' (a method and a property cannot share a name)
    If InStr(Seen, "|" & Name & " " & Kind & "|") > 0 Then Exit Function
    If Kind = 1 Then
        If InStr(Seen, "|" & Name & " ") > 0 Then Exit Function
    ElseIf InStr(Seen, "|" & Name & " 1|") > 0 Then
        Exit Function
    End If
    Seen = Seen & Name & " " & Kind & "|"
    IsNew = True
End Function

' A property of an interface that is only called by number, from its description as a variable.
Private Sub WriteProperty(ByVal Tb As TextBuilder, ByVal T As Long, ByRef V As TlbVar, ByRef Seen As String)
    Dim M As Mapped, none() As Mapped, nm() As String
    MapDesc mTypeLib(T), V.Desc, M
    If M.Kind = MK_NONE Or M.Level > 0 Then Exit Sub
    ReDim none(0 To 1): ReDim nm(0 To 1)
    If IsNew(Seen, V.Name, 2) Then
        Tb.Append "Public Property Get [" & V.Name & "]() As " & M.Text & IIf(M.Kind = MK_ARRAY, "()", "") & vbLf
        If V.MemId = 0 Then Tb.Append "Attribute [" & V.Name & "].VB_UserMemId = 0" & vbLf
        WriteByNumber Tb, V.Name, V.MemId, 2, none, nm, 0, M, True, False
        Tb.Append "End Property" & vbLf
    End If
    If (V.Flags And 1) <> 0 Or M.Kind = MK_ARRAY Then Exit Sub       ' read only
    none(0) = M: nm(0) = "[@v]"
    If M.Kind <> MK_OBJECT Then If IsNew(Seen, V.Name, 4) Then WritePut Tb, V.Name, V.MemId, "", "Let", M, none, nm
    If M.Kind = MK_OBJECT Or M.Kind = MK_VARIANT Then If IsNew(Seen, V.Name, 8) Then WritePut Tb, V.Name, V.MemId, "", "Set", M, none, nm
End Sub

Private Sub WritePut(ByVal Tb As TextBuilder, ByVal Name As String, ByVal Id As Long, ByVal List As String, ByVal Word As String, ByRef M As Mapped, _
    ByRef Ms() As Mapped, ByRef Names() As String)
    Tb.Append "Public Property " & Word & " [" & Name & "](" & List & "ByVal [@v] As " & M.Text & ")" & vbLf
    WriteByNumber Tb, Name, Id, IIf(Word = "Set", 8, 4), Ms, Names, 1, M, False, False
    Tb.Append "End Property" & vbLf
End Sub

' One function of the type.
Private Sub WriteFunc(ByVal Tb As TextBuilder, ByVal T As Long, ByRef F As TlbFunc, ByRef P() As TlbParam, ByVal Vtable As Boolean, ByVal IdText As String, _
    ByRef Seen As String, ByVal HasSet As Boolean)
    Dim ms() As Mapped, nm() As String, pn() As Long, n As Long, k As Long, x As Long, L As Long, res As Mapped, ret As Long, gives As Boolean, list As String
    Dim one As String, late As Boolean, rest As Boolean, invoke As Long, status As Boolean, head As String, attr As String, all As Long, asValue As Boolean, count As Long
    L = mTypeLib(T)
    invoke = F.Invoke
    all = F.ParamCount
    ReDim ms(0 To all): ReDim nm(0 To all): ReDim pn(0 To all)
    ' the result
    ret = -1
    status = Vtable And mLib(L).DescVt(F.Result) = VT_HRESULT
    For k = 0 To all - 1
        MapDesc L, P(F.First + k).Desc, ms(k)
        If ms(k).Kind = MK_NONE Then Exit Sub
        If ms(k).Rich And ms(k).Level = 0 And ms(k).Size <= 8 Then Exit Sub
        If (P(F.First + k).Flags And PARAMFLAG_RETVAL) <> 0 And Vtable Then ret = k
        If L = mOwn And ms(k).Kind = MK_OBJECT And ms(k).Own = "" Then
            one = mServer.SpecialType(mType(T).Name & "." & F.Name & "." & invoke & "." & IIf(ret = k, "r", CStr(k)))
            If one <> "" Then ms(k).Text = one: ms(k).Own = "*"
        End If
    Next
    If ret < 0 And invoke = 2 And Vtable And status And all > 0 Then
        If (P(F.First + all - 1).Flags And OUT_PARAM) <> 0 Then ret = all - 1
    End If
    If ret >= 0 Then
        res = ms(ret)
        If res.Level = 0 Then Exit Sub
        res.Level = 0
        gives = True
        If res.Kind = MK_WIDE Or res.Kind = MK_NARROW Then res.Kind = MK_NUMBER: res.Text = "LongPtr"
    ElseIf Not status And mLib(L).DescVt(F.Result) <> VT_VOID Then
        MapDesc L, F.Result, res
        gives = True
        If Vtable Then
            ' a value in a register: a whole number of 32 bits at most
            If res.Kind <> MK_NUMBER Or res.Level > 0 Then Exit Sub
            If res.Text = "LongPtr" Or res.Text = "LongLong" Then Exit Sub
        ElseIf mLib(L).DescVt(F.Result) = VT_HRESULT Then
            gives = False
        ElseIf res.Kind = MK_NONE Or res.Level > 0 Then
            Exit Sub
        End If
    End If
    If gives And res.Kind = MK_RECORD And Not Vtable Then Exit Sub
    ' the parameters that a caller sees
    rest = (F.OptCount = -1)
    count = 0
    For k = 0 To all - 1
        If k <> ret And (P(F.First + k).Flags And LCID_PARAM) = 0 Then count = count + 1
    Next
    If (invoke = 4 Or invoke = 8) And count = 0 Then Exit Sub
    For k = 0 To all - 1
        x = F.First + k
        If k <> ret And (P(x).Flags And LCID_PARAM) = 0 Then
            n = n + 1
            pn(n) = k
            asValue = (n = count And (invoke = 4 Or invoke = 8))
            nm(k) = ParamName(P(x).Name, k, F.Name)
            If asValue Then nm(k) = "[@v]"
            If rest And n = count And Not asValue Then
                If ms(k).Kind <> MK_ARRAY Or ms(k).Text <> "Variant" Then Exit Sub
                one = "ParamArray " & nm(k) & "() As Variant"
                ms(k).Size = -1
            Else
                If Not Vtable And (ms(k).Kind = MK_RECORD Or ms(k).Kind = MK_WIDE Or ms(k).Kind = MK_NARROW) Then Exit Sub
                If (ms(k).Kind = MK_WIDE Or ms(k).Kind = MK_NARROW) And ms(k).Level > 0 Then ms(k).Kind = MK_NUMBER: ms(k).Text = "LongPtr"
                one = "ByRef "
                If asValue Or (ms(k).Level = 0 And ms(k).Kind <> MK_ARRAY) Then one = "ByVal "
                If ms(k).Kind = MK_RECORD Or ms(k).Kind = MK_ARRAY Then one = "ByRef "
                If Not asValue Then
                    If (P(x).Flags And (OPT_PARAM Or PARAMFLAG_HASDEFAULT)) <> 0 Then late = True
                    If F.OptCount > 0 And n > count - F.OptCount Then late = True
                    If late And (ms(k).Kind = MK_ARRAY Or ms(k).Kind = MK_RECORD) Then late = False
                    If late Then one = "Optional " & one
                End If
                one = one & nm(k) & IIf(ms(k).Kind = MK_ARRAY, "()", "") & " As " & ms(k).Text
                If late And Not asValue Then one = one & DefaultText(P(x), ms(k))
            End If
            If list <> "" Then list = list & ", "
            list = list & one
        End If
    Next
    ' the declaration
    If F.MemId = 0 Then attr = "Attribute [" & F.Name & "].VB_UserMemId = 0" & vbLf
    If F.MemId = -4 And n = 0 And gives Then attr = "Attribute [" & F.Name & "].VB_UserMemId = -4" & vbLf
    head = " [" & F.Name & "](" & list & ")"
    If gives Then head = head & " As " & res.Text & IIf(res.Kind = MK_ARRAY, "()", "")
    Select Case invoke
    Case 2
        If Not gives Then Exit Sub
        If Not IsNew(Seen, F.Name, 2) Then Exit Sub
        head = "Public Property Get" & head & vbLf & attr
        one = "End Property"
    Case 4, 8
        If gives And ret >= 0 Then Exit Sub
        gives = False
        k = pn(n)
        If invoke = 4 And (ms(k).Kind = MK_OBJECT Or (ms(k).Kind = MK_VARIANT And Not HasSet And mFace Is Nothing)) Then
            ' an object is given with Set
            If IsNew(Seen, F.Name, 8) Then
                Tb.Append "Public Property Set [" & F.Name & "](" & list & ")" & vbLf
                WriteBody Tb, T, F, P, ms, nm, pn, n, ret, res, gives, status, Vtable, IdText, 8
                Tb.Append "End Property" & vbLf
            End If
            If ms(k).Kind = MK_OBJECT Then Exit Sub
        End If
        If invoke = 8 And ms(k).Kind <> MK_OBJECT And ms(k).Kind <> MK_VARIANT Then Exit Sub
        If Not IsNew(Seen, F.Name, invoke) Then Exit Sub
        head = "Public Property " & IIf(invoke = 4, "Let", "Set") & " [" & F.Name & "](" & list & ")" & vbLf
        one = "End Property"
    Case Else
        If Not IsNew(Seen, F.Name, 1) Then Exit Sub
        head = "Public " & IIf(gives, "Function", "Sub") & head & vbLf & attr
        one = IIf(gives, "End Function", "End Sub")
    End Select
    Tb.Append head
    WriteBody Tb, T, F, P, ms, nm, pn, n, ret, res, gives, status, Vtable, IdText, invoke
    Tb.Append one & vbLf
End Sub

' The statements of a member. Pn(1 to N): the parameters that the caller sees.
Private Sub WriteBody(ByVal Tb As TextBuilder, ByVal T As Long, ByRef F As TlbFunc, ByRef P() As TlbParam, ByRef Ms() As Mapped, ByRef Names() As String, _
    ByRef Pn() As Long, ByVal N As Long, ByVal Ret As Long, ByRef Res As Mapped, ByVal Gives As Boolean, ByVal Status As Boolean, ByVal Vtable As Boolean, _
    ByVal IdText As String, ByVal Invoke As Long)
    Dim k As Long, args As String, made As Long, pre As String, a As String, some() As Mapped, nm() As String, own As String, after As String, done As String, onlyOut As Boolean, slot As Long, who As String
    Dim near As String, again As String, nears As Long, was As Long
    If Not mFace Is Nothing Then WriteThunk T, F, P, Ms, Pn, N, Ret, Res, Gives, Status, IdText, Invoke: Exit Sub
    If Not Vtable Then
        ReDim some(0 To N): ReDim nm(0 To N)
        For k = 1 To N
            some(k - 1) = Ms(Pn(k)): nm(k - 1) = Names(Pn(k))
        Next
        WriteByNumber Tb, F.Name, F.MemId, Invoke, some, nm, N, Res, Gives, False
        Exit Sub
    End If
    own = "[" & F.Name & "]"
    For k = 0 To F.ParamCount - 1
        was = nears
        If k = Ret Then
            Select Case Res.Kind
            Case MK_TEXT: a = Cell(pre, made, "ComArg", 18, "VarPtr(" & own & ")")
            Case MK_VARIANT: a = Cell(pre, made, "ComArg", 20, "VarPtr(" & own & ")")
            Case MK_ARRAY
                pre = "Dim [@r]() As " & Res.Text & vbLf & pre
                If Res.Own <> "" Then
                    pre = pre & "Dim [@g] As LongPtr, [@gn]() As " & Res.Text & vbLf
                    a = "VarPtr([@g])"
                    done = done & "If [@h] >= 0 Then " & ArrayIn(Res, "[@r]", "[@g]") & ArrayBack(Res, a, "[@gn]", "2")
                Else
                    a = Cell(pre, made, "ComArray", 1, "[@r]")
                End If
                after = own & " = [@r]" & vbLf
            Case Else
                a = "VarPtr(" & own & ")"
                If Res.Rich Then
                    pre = pre & "Dim [@b](0 To " & Res.Size \ 4 & ") As LongLong, [@n] As " & Res.Text & vbLf
                    a = "VarPtr([@b](0))"
                    done = done & Turner("@in_", Res) & " " & a & ", " & own & vbLf & Turner("@out_", Res) & " " & a & ", [@n], 2" & vbLf
                ElseIf Res.Own <> "" Then
                    pre = pre & Given(Res, "[@g]", "Nothing")
                    a = "VarPtr([@g])"
                    after = "Set " & own & " = " & Taken(Res, "ObjPtr([@g])") & vbLf
                End If
            End Select
        ElseIf (P(F.First + k).Flags And LCID_PARAM) <> 0 Then
            a = "SysTextLcid()"
        Else
            onlyOut = (P(F.First + k).Flags And (IN_PARAM Or OUT_PARAM)) = OUT_PARAM
            Select Case Ms(k).Kind
            Case MK_TEXT
                If Ms(k).Level = 0 Then
                    a = Cell(pre, made, "ComArg", 1, "StrPtr(" & Names(k) & ")")
                Else
                    a = Cell(pre, made, "ComArg", IIf(onlyOut, 18, 2), "VarPtr(" & Names(k) & ")")
                End If
            Case MK_VARIANT
                If Ms(k).Level = 0 Or (P(F.First + k).Flags And OUT_PARAM) = 0 Then
                    a = Cell(pre, made, "ComArg", 3, "VarPtr(" & Names(k) & ")")
                Else
                    a = Cell(pre, made, "ComArg", IIf(onlyOut, 20, 4), "VarPtr(" & Names(k) & ")")
                End If
            Case MK_ARRAY
                If Ms(k).Size = -1 Then
                    a = Cell(pre, made, "ComRest", Ms(k).Level, Names(k))
                ElseIf Ms(k).Own <> "" Then
                    pre = pre & "Dim [@g" & k & "] As LongPtr" & vbLf & ArrayBack(Ms(k), "VarPtr([@g" & k & "])", Names(k), "1")
                    a = IIf(Ms(k).Level = 0, "[@g" & k & "]", "VarPtr([@g" & k & "])")
                    If Ms(k).Level > 0 Then done = done & "If [@h] >= 0 Then " & ArrayIn(Ms(k), Names(k), "[@g" & k & "]")
                    done = done & ArrayBack(Ms(k), "VarPtr([@g" & k & "])", Names(k), "2")
                Else
                    a = Cell(pre, made, "ComArray", Ms(k).Level, Names(k))
                End If
            Case MK_OBJECT
                If Ms(k).Own <> "" Then
                    pre = pre & Given(Ms(k), "[@g" & k & "]", IIf(onlyOut, "Nothing", Names(k)))
                    If Ms(k).Level = 0 Then
                        a = "ObjPtr([@g" & k & "])"
                    Else
                        a = "VarPtr([@g" & k & "])"
                        after = after & "Set " & Names(k) & " = " & Taken(Ms(k), "ObjPtr([@g" & k & "])") & vbLf
                    End If
                ElseIf Ms(k).Level = 0 And Ms(k).Size = 1 Then
                    a = Cell(pre, made, "ComArg", 5, "ObjPtr(" & Names(k) & ")")
                ElseIf Ms(k).Level = 0 Then
                    a = "ObjPtr(" & Names(k) & ")"
                    If Ms(k).Iid <> "" Then nears = nears + 1: near = near & "[@q](" & nears + 1 & ") = ComNear(" & a & ", " & Ms(k).Iid & ", VarPtr([@q](0)))" & vbLf
                Else
                    If onlyOut Then pre = pre & "Set " & Names(k) & " = Nothing" & vbLf
                    a = "VarPtr(" & Names(k) & ")"
                End If
            Case MK_NARROW: a = Cell(pre, made, "ComArg", 6, "StrPtr(" & Names(k) & ")")
            Case MK_WIDE: a = "StrPtr(" & Names(k) & ")"
            Case MK_CURRENCY: a = IIf(Ms(k).Level = 0, "MemLongLong(VarPtr(" & Names(k) & "))", "VarPtr(" & Names(k) & ")")
            Case MK_RECORD
                a = "VarPtr(" & Names(k) & ")"
                If Ms(k).Rich Then
                    ' (twice the room: a library for 32 bits tells the size there)
                    pre = pre & "Dim [@b" & k & "](0 To " & Ms(k).Size \ 4 & ") As LongLong, [@n" & k & "] As " & Ms(k).Text & vbLf
                    a = "VarPtr([@b" & k & "](0))"
                    If Not onlyOut Then pre = pre & Turner("@out_", Ms(k)) & " " & a & ", " & Names(k) & ", 1" & vbLf
                    If Ms(k).Level > 0 And (P(F.First + k).Flags And (IN_PARAM Or OUT_PARAM)) <> IN_PARAM Then done = done & Turner("@in_", Ms(k)) & " " & a & ", " & Names(k) & vbLf
                    done = done & Turner("@out_", Ms(k)) & " " & a & ", [@n" & k & "], 2" & vbLf
                ElseIf Ms(k).Level = 0 Then
                    Select Case Ms(k).Size
                    Case 1: a = "MemByte(" & a & ")"
                    Case 2: a = "MemInteger(" & a & ")"
                    Case 4: a = "MemLong(" & a & ")"
                    Case 8: a = "MemLongLong(" & a & ")"
                    End Select
                End If
            Case MK_DECIMAL: a = "VarPtr(" & Names(k) & ")"
            Case Else: a = IIf(Ms(k).Level = 0, Names(k), "VarPtr(" & Names(k) & ")")
            End Select
        End If
        args = args & ", " & a
        again = again & ", " & IIf(nears > was, "[@q](" & nears + 1 & ")", a)
    Next
    who = ", StrPtr(""" & F.Name & "' of object '" & mType(T).Name & """)"
    slot = SlotNumber(T, F)
    If made > 0 Then Tb.Append "Dim [@f](0 To " & (made * CELLS - 1) & ") As LongLong" & vbLf
    Tb.Append "Dim [@h] As Long" & vbLf & pre
    If made > 0 Then If InStr(1, mType(T).Guid, "42C642C1-97E1-11CF-978F-00A02463E06F", vbTextCompare) > 0 Then _
        Tb.Append "If ProjectCarried Then ComKept ObjPtr(Me), VarPtr([@f](0)), " & made & vbLf          ' IDictionary: SysCom.ArgKept
    Tb.Append "[@h] = ComCall(ObjPtr(Me), " & slot & args & ")" & vbLf
    If Status Then
        ' The object, or one of the arguments, is what another thread got from COM: with one that this thread may use (SysCom.ComNear). Nothing has been called yet.
        Tb.Append "If ProjectCarried Then" & vbLf & "If [@h] = &H8001010E Then" & vbLf & "Dim [@q](0 To " & nears + 2 & ") As LongLong" & vbLf & _
            "[@q](1) = ComNear(ObjPtr(Me), " & IdText & ", VarPtr([@q](0)))" & vbLf & near & _
            "If [@q](0) <> 0 Then [@h] = ComCall([@q](1), " & slot & again & ")" & vbLf & "ComFar VarPtr([@q](1)), " & nears + 1 & vbLf & "End If" & vbLf & "End If" & vbLf
    End If
    Tb.Append done
    If made > 0 Then
        Tb.Append "ComDone VarPtr([@f](0)), " & made & ", " & IIf(Status, "[@h]", "0") & ", ObjPtr(Me), " & IdText & who & vbLf
    ElseIf Status Then
        Tb.Append "If [@h] < 0 Then ComFail [@h], ObjPtr(Me), " & IdText & who & vbLf
    End If
    If Gives And Ret < 0 Then
        Select Case Res.Text
        Case "Boolean": Tb.Append own & " = (([@h] And &HFFFF&) <> 0)" & vbLf
        Case "Byte": Tb.Append own & " = [@h] And 255" & vbLf
        Case "Integer": Tb.Append own & " = MemInteger(VarPtr([@h]))" & vbLf
        Case Else: Tb.Append own & " = [@h]" & vbLf
        End Select
    End If
    Tb.Append after
End Sub

' One more converted argument: Pre gets the statement that makes it; what is handed to the object.
Private Function Cell(ByRef Pre As String, ByRef Count As Long, ByVal Helper As String, ByVal Kind As Long, ByVal Text As String) As String
    Pre = Pre & Helper & " VarPtr([@f](0)), " & Count & ", " & Kind & ", " & Text & vbLf
    Cell = "[@f](" & (Count * CELLS + CELLS - 1) & ")"
    Count = Count + 1
End Function

' The statements of a member that is called by its number, through IDispatch. For a Let or Set the last of the N parameters is the value.
Private Sub WriteByNumber(ByVal Tb As TextBuilder, ByVal Name As String, ByVal Id As Long, ByVal Invoke As Long, ByRef Ms() As Mapped, ByRef Names() As String, _
    ByVal N As Long, ByRef Res As Mapped, ByVal Gives As Boolean, ByVal Unused As Boolean)
    Dim k As Long, a As String, own As String, kind As Long, rest As String, count As Long, room As String
    own = "[" & Name & "]"
    kind = Invoke
    If kind = 1 And Gives Then kind = 3
    If kind = 2 Then kind = 3
    count = N
    rest = "0"
    Tb.Append "Dim [@a](0 To " & N & ") As LongLong, [@b](0 To " & (3 * N + 2) & ") As LongLong" & vbLf
    For k = 0 To N - 1
        If Ms(k).Size = -1 Then
            count = count - 1
            Tb.Append "ComBoxArray VarPtr([@b](" & 3 * k & ")), " & Names(k) & vbLf
            rest = "VarPtr([@b](" & 3 * k & "))"
        Else
            If Ms(k).Kind = MK_VARIANT And Ms(k).Level = 0 Then
                a = "VarPtr(" & Names(k) & ")"
            Else
                a = "VarPtr([@b](" & 3 * k & "))"
                If Ms(k).Kind = MK_ARRAY Then
                    Tb.Append "ComBoxArray " & a & ", " & Names(k) & vbLf
                Else
                    Tb.Append "ComBox " & a & ", " & WordOfType(Ms(k)) & ", " & IIf(Ms(k).Level > 0 And Names(k) <> "[@v]", 1, 0) & ", VarPtr(" & Names(k) & ")" & vbLf
                End If
            End If
            Tb.Append "[@a](" & k & ") = " & a & vbLf
        End If
    Next
    If kind = 4 Or kind = 8 Then count = count - 1
    room = "0"
    If Gives Then
        room = "VarPtr([@r])"
        If Res.Kind = MK_VARIANT Then room = "VarPtr(" & own & ")" Else Tb.Append "Dim [@r] As Variant" & vbLf
    End If
    Tb.Append "ComById ObjPtr(Me), " & LongText(Id) & ", " & kind & ", VarPtr([@a](0)), " & count & ", " & rest & ", " & room & vbLf
    If Gives And Res.Kind <> MK_VARIANT Then Tb.Append IIf(Res.Kind = MK_OBJECT, "Set ", "") & own & " = [@r]" & vbLf
End Sub

' The type word of a Variant with such a value.
Private Function WordOfType(ByRef M As Mapped) As Long
    Select Case M.Text
    Case "Integer": WordOfType = 2
    Case "Long": WordOfType = 3
    Case "Single": WordOfType = 4
    Case "Double": WordOfType = 5
    Case "Currency": WordOfType = 6
    Case "Date": WordOfType = 7
    Case "String": WordOfType = 8
    Case "Boolean": WordOfType = 11
    Case "Variant": WordOfType = 12
    Case "Decimal": WordOfType = 14
    Case "Byte": WordOfType = 17
    Case "LongLong", "LongPtr": WordOfType = 20
    Case Else: WordOfType = 9
    End Select
End Function

' ---------------------------------------------------------------- constants

Private Function LongText(ByVal N As Long) As String
    If N = &H80000000 Then LongText = "&H80000000" Else LongText = CStr(N)
End Function

' " = value" of an Optional parameter with a default value, or "".
Private Function DefaultText(ByRef P As TlbParam, ByRef M As Mapped) As String
    Dim s As String, ty As String
    If (P.Flags And PARAMFLAG_HASDEFAULT) = 0 Then Exit Function
    If M.Kind = MK_OBJECT Or M.Kind = MK_ARRAY Or M.Kind = MK_RECORD Then Exit Function
    s = ConstText(P.Value, ty)
    If s = "" Then Exit Function
    If M.Text = "Boolean" And ty <> "String" Then s = IIf(P.Value.Low = 0 And P.Value.High = 0, "False", "True")
    If (ty = "String") <> (M.Text = "String") And M.Text <> "Variant" Then Exit Function
    DefaultText = " = " & s
End Function

' The constant V as UBE writes it, and its type; "": it is none.
Private Function ConstText(ByRef V As TlbValue, ByRef TypeText As String) As String
    Dim two As TwoLongs, d As OneDouble, s As OneSingle, c As OneCurrency
    two.A = V.Low: two.B = V.High
    TypeText = "Long"
    Select Case V.Vt
    Case 2, 3, 16, 17, 18, 19, 22, 23, VT_HRESULT: ConstText = LongText(V.Low)
    Case 10: If V.Low <> &H80020004 Then ConstText = LongText(V.Low)
    Case 4: LSet s = two: TypeText = "Single": ConstText = Trim$(Str$(s.S)) & "!"
    Case VT_R8, VT_DATE: LSet d = two: TypeText = "Double": ConstText = Trim$(Str$(d.D)) & "#"
    Case VT_CY: LSet c = two: TypeText = "Currency": ConstText = Trim$(Str$(c.C)) & "@"
    Case 11: TypeText = "Boolean": ConstText = IIf(V.Low = 0, "False", "True")
    Case VT_I8, VT_UI8: TypeText = "LongLong": ConstText = "&H" & Hex$(V.High) & Right$("0000000" & Hex$(V.Low), 8) & "^"
    Case VT_BSTR: TypeText = "String": ConstText = QuotedText(V.Text)
    End Select
End Function

Private Function QuotedText(ByVal Text As String) As String
    Dim i As Long, ch As String, s As String
    s = """"
    For i = 1 To Len(Text)
        ch = Mid$(Text, i, 1)
        Select Case ch
        Case """": s = s & """"""
        Case vbCr: s = s & """ & vbCr & """
        Case vbLf: s = s & """ & vbLf & """
        Case vbTab: s = s & """ & vbTab & """
        Case vbNullChar: s = s & """ & vbNullChar & """
        Case Else: s = s & ch
        End Select
    Next
    QuotedText = s & """"
End Function
