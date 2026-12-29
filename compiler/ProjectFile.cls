VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ProjectFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The modules of a program: read from a project file (.ube, or VB6's .vbp; owner, 2026-12-26) or taken
' from a single .bas file. std-lib's own project files are read the same way.
Option Explicit

Public Name As String            ' the project's Name= (the program's name for Err.Source)
Public Console As Boolean        ' Console=Yes
Public OutOfProcess As Boolean   ' Type=OleExe: a program whose Public classes other programs use (Component too, where that is possible)
Public Component As Boolean      ' Type=OleDll: a library whose Public classes others use
Public OffersControls As Boolean ' Type=Control: such a library, whose Public UserControls others put on their forms (Component too)
Public Description As String      ' what others see of it
Public CondComp As String        ' CondComp="A = 1 : B = 2": the project's compiler constants
Public Title As String           ' App.Title; the project's name when the file has none
Public HelpFile As String
Public Unattended As Boolean     ' Unattended=1: no boxes, MsgBox and InputBox write to the log
Public ExeName As String         ' ExeName32=: the program to make when the command line names none
Public Major As Long             ' the version of the program (App.Major ...)
Public Minor As Long
Public Revision As Long
Public Comments As String
Public CompanyName As String
Public FileDescription As String
Public LegalCopyright As String
Public LegalTrademarks As String
Public ProductName As String
Public IconForm As String         ' the form whose icon the program file gets
Public HasVersion As Boolean     ' the file has a line about the version: the program gets a version resource
Public ResPath As String         ' ResFile32=: the .res file with the program's resources, and the line that names it
Public ResLine As Long
Public LibraryPath As String     ' Library=: the folder of the standard library for this project, "" for the compiler's own,
Public LibraryPlace As String    ' and the line that names it: "file(line)"
Public CopyCount As Long         ' the LibraryCopy= lines: the library's file, the project's, and the place of the line
Private mCopyFrom() As String
Private mCopyTo() As String
Private mCopyPlace() As String
Public OlderPath As String       ' CompatibleEXE32=: the older component whose numbers this one keeps, "": there is none,
Public OlderPlace As String      ' the line that names it: "file(line)",
Public OlderMode As Long         ' and CompatibleMode=: 1 its library's and classes', 2 so that programs made for it go on running
Public Bare As Boolean           ' Bare=Yes: a program without an operating system, as the option -bare,
Public Address As String         ' and Address=: the one it is made for, as the option -address
Public Warnings As String        ' the same for warnings
Public Faults As String          ' errors in lines of the project file: "file(line): error: text", one per line

Public RefCount As Long          ' the Reference= lines: what each says, and its place ("file(line): warning: ")
Private mRef() As String
Private mRefPlace() As String
Public HostCount As Long         ' the same of the Object= lines: libraries of ActiveX controls
Private mHost() As String
Private mHostPlace() As String

Private mModName() As String
Private mModPath() As String
Private mModLibrary() As Boolean
Private mModInternal() As Boolean
Private mModClass() As Boolean
Private mModForm() As Boolean
Private mModOuter() As Boolean
Private mModPage() As Boolean
Private mModDoc() As Boolean
Private mCount As Long

Private Sub Class_Initialize()
    ReDim mModName(0 To 15): ReDim mModPath(0 To 15): ReDim mModLibrary(0 To 15): ReDim mModInternal(0 To 15)
    ReDim mModClass(0 To 15): ReDim mModForm(0 To 15): ReDim mModOuter(0 To 15): ReDim mModPage(0 To 15): ReDim mModDoc(0 To 15)
    ReDim mRef(0 To 15): ReDim mRefPlace(0 To 15)
    ReDim mHost(0 To 15): ReDim mHostPlace(0 To 15)
    Major = 1
End Sub

' The address that Text names (&H7C00, 0x7C00 or 31744) as the linker reads it; "": it is none, or no multiple of 16.
Public Function LinkAddress(ByVal Text As String) As String
    Dim k As Long, hexed As String, v As Double
    Text = UCase$(Trim$(Text))
    If Left$(Text, 2) = "&H" Or Left$(Text, 2) = "0X" Then
        hexed = Mid$(Text, 3)
        If Right$(hexed, 1) = "&" Or Right$(hexed, 1) = "^" Then hexed = Left$(hexed, Len(hexed) - 1)
        For k = 1 To Len(hexed)
            If InStr("0123456789ABCDEF", Mid$(hexed, k, 1)) = 0 Then Exit Function
        Next
    Else
        If Text = "" Or Len(Text) > 9 Then Exit Function
        For k = 1 To Len(Text)
            If InStr("0123456789", Mid$(Text, k, 1)) = 0 Then Exit Function
        Next
        hexed = Hex$(CLng(Text))
    End If
    Do While Len(hexed) > 1 And Left$(hexed, 1) = "0"
        hexed = Mid$(hexed, 2)
    Loop
    If hexed = "" Or Len(hexed) > 16 Or Right$(hexed, 1) <> "0" Then Exit Function
    LinkAddress = "0x" & hexed
End Function

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Reference(ByVal i As Long) As String
    Reference = mRef(i)
End Property

' The file of the library (small letters, "win-lib/Desktop.bas") that copy i is of, the project's file, and "file(line)".
Public Property Get CopyFrom(ByVal i As Long) As String
    CopyFrom = mCopyFrom(i)
End Property

Public Property Get CopyTo(ByVal i As Long) As String
    CopyTo = mCopyTo(i)
End Property

Public Property Get CopyPlace(ByVal i As Long) As String
    CopyPlace = mCopyPlace(i)
End Property

Public Property Get HostLine(ByVal i As Long) As String
    HostLine = mHost(i)
End Property

Public Property Get HostPlace(ByVal i As Long) As String
    HostPlace = mHostPlace(i)
End Property

' Path has the line Object= Value as its line LineNo. (Forms name again what the project names.)
Public Sub AddHost(ByVal Value As String, ByVal Path As String, ByVal LineNo As Long)
    Dim i As Long, file As String
    file = LCase$(Trim$(Mid$(Value, InStrRev(Value, ";") + 1)))
    ' (that one is built in)
    If Replace(file, """", "") = "sysinfo.ocx" Then Exit Sub
    Value = Trim$(Replace(Value, """", ""))
    For i = 0 To HostCount - 1
        If LCase$(Left$(mHost(i), InStr(mHost(i) & "}", "}"))) = LCase$(Left$(Value, InStr(Value & "}", "}"))) Then Exit Sub
    Next
    If HostCount > UBound(mHost) Then ReDim Preserve mHost(0 To HostCount * 2): ReDim Preserve mHostPlace(0 To HostCount * 2)
    mHost(HostCount) = Value
    mHostPlace(HostCount) = Path & "(" & CStr(LineNo) & "): warning: "
    HostCount = HostCount + 1
End Sub

Public Property Get ReferencePlace(ByVal i As Long) As String
    ReferencePlace = mRefPlace(i)
End Property

Public Property Get ModName(ByVal i As Long) As String
    ModName = mModName(i)
End Property

Public Property Get ModPath(ByVal i As Long) As String
    ModPath = mModPath(i)
End Property

Public Property Get ModLibrary(ByVal i As Long) As Boolean
    ModLibrary = mModLibrary(i)
End Property

Public Property Get ModInternal(ByVal i As Long) As Boolean
    ModInternal = mModInternal(i)
End Property

Public Property Get ModClass(ByVal i As Long) As Boolean
    ModClass = mModClass(i)
End Property

' The module is a form's file, or that of a UserControl, a PropertyPage or a UserDocument.
Public Property Get ModForm(ByVal i As Long) As Boolean
    ModForm = mModForm(i)
End Property

' The module has no file: it is what the forms see of the UserControl before it (compiler/DESIGN.md "UserControls").
Public Property Get ModOuter(ByVal i As Long) As Boolean
    If i < mCount Then ModOuter = mModOuter(i)
End Property

' The module is a PropertyPage's file.
Public Property Get ModPage(ByVal i As Long) As Boolean
    ModPage = mModPage(i)
End Property

' The module is a UserDocument's file.
Public Property Get ModDoc(ByVal i As Long) As Boolean
    ModDoc = mModDoc(i)
End Property

' "name|name|": the program's UserDocuments.
Public Property Get DocNames() As String
    Dim i As Long
    For i = 0 To mCount - 1
        If mModDoc(i) Then DocNames = DocNames & mModName(i) & "|"
    Next
End Property

' "|name|name|", in small letters: its property pages.
Public Property Get PageNames() As String
    Dim i As Long
    PageNames = "|"
    For i = 0 To mCount - 1
        If mModPage(i) And Not mModLibrary(i) Then PageNames = PageNames & LCase$(mModName(i)) & "|"
    Next
End Property

' "|name|name|": the program's UserControls.
Public Property Get ControlNames() As String
    Dim i As Long
    ControlNames = "|"
    For i = 1 To mCount - 1
        If mModOuter(i) Then ControlNames = ControlNames & mModName(i - 1) & "|"
    Next
End Property

Public Sub AddModule(ByVal ModuleName As String, ByVal Path As String, ByVal IsLibrary As Boolean, ByVal Internal As Boolean, _
    ByVal IsClass As Boolean)
    If mCount > UBound(mModName) Then
        Dim k As Long
        k = mCount * 2 + 1
        ReDim Preserve mModName(0 To k): ReDim Preserve mModPath(0 To k)
        ReDim Preserve mModLibrary(0 To k): ReDim Preserve mModInternal(0 To k): ReDim Preserve mModClass(0 To k): ReDim Preserve mModForm(0 To k)
        ReDim Preserve mModOuter(0 To k): ReDim Preserve mModPage(0 To k): ReDim Preserve mModDoc(0 To k)
    End If
    mModName(mCount) = ModuleName
    mModPath(mCount) = Path
    mModLibrary(mCount) = IsLibrary
    mModInternal(mCount) = Internal
    mModClass(mCount) = IsClass
    mCount = mCount + 1
End Sub

' Reads a project file and adds its modules. Returns "" or an error message.
' Lines used: Module=Name; path   Class=Name; path   Name="..."   Console=Yes   CondComp="A = 1 : B = 2"
' Title= HelpFile= Startup= ExeName32= Path32= Unattended= MajorVer= MinorVer= RevisionVer= Version...=
' Form=path, UserControl=path, PropertyPage=path, UserDocument=path (the name is in the file)   ResFile32="file.res" (of two such lines the last counts, as in VB6)
' Library=folder (UBE: the standard library for this project)
' LibraryCopy=Strings.bas; Strings.bas (UBE: the library's file, and the project's with changed procedures of it)
' CompatibleEXE32="old.dll"   CompatibleMode="0", "1" or "2" (a component: compiler/DESIGN.md)
' Bare=Yes   Address=&H100000 (UBE: a program without an operating system)
' Internal=Mod1,Mod2 (UBE: modules whose public names only std-lib sees). Other lines (VB6's own) are
' skipped.
Public Function Load(ByVal Path As String, ByVal IsLibrary As Boolean) As String
    Dim text As String, lines() As String, i As Long, ln As String, key As String, value As String
    Dim folder As String, p As Long, internalList As String, first As Long, outFolder As String, section As String
    If Not SourceThere(Path) Then Load = "the project file " & Path & " was not found": Exit Function
    text = SourceText(Path)
    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    lines = Split(text, vbLf)
    folder = FolderOf(Path)
    first = mCount
    For i = 0 To UBound(lines)
        ln = Trim$(lines(i))
        ' of the sections only [UBE] is read: the place for lines that VB6 does not know, which it refuses among its own
        If Left$(ln, 1) = "[" Then section = LCase$(ln)
        p = InStr(ln, "=")
        If p > 1 And (section = "" Or section = "[ube]") Then
            key = LCase$(Trim$(Left$(ln, p - 1)))
            value = Trim$(Mid$(ln, p + 1))
            Select Case key
            Case "module", "class"
                Dim sc As String, nm As String, fp As String
                p = InStr(value, ";")
                If p = 0 Then Load = Path & ": a " & key & "= line needs ""Name; file""": Exit Function
                nm = Trim$(Left$(value, p - 1))
                fp = Trim$(Mid$(value, p + 1))
                ' a project file's folders are written with "\" (as VB6 writes them); Linux needs "/"
                If PathSeparator() = "/" Then fp = Replace(fp, "\", "/")
                If Not IsAbsolute(fp) Then fp = folder & PathSeparator() & fp
                AddModule nm, fp, IsLibrary, False, (key = "class")
            Case "form", "usercontrol", "propertypage", "userdocument"
                fp = value
                If PathSeparator() = "/" Then fp = Replace(fp, "\", "/")
                If Not IsAbsolute(fp) Then fp = folder & PathSeparator() & fp
                nm = fp
                If SourceThere(fp) Then nm = ModuleNameOf(fp)
                AddModule nm, fp, IsLibrary, False, True
                mModForm(mCount - 1) = True
                mModPage(mCount - 1) = (key = "propertypage")
                mModDoc(mCount - 1) = (key = "userdocument")
                If key = "usercontrol" Then
                    AddModule nm & "@", fp, IsLibrary, False, True
                    mModOuter(mCount - 1) = True
                End If
            Case "designer"
                Load = Path & ": " & Trim$(Left$(ln, InStr(ln, "=") - 1)) & " files are not supported yet"
                Exit Function
            Case "type"
                If Not IsLibrary Then
                    Select Case LCase$(Unquote(value))
                    Case "exe"
                    Case "oledll": Component = True
                    Case "oleexe": Component = True: OutOfProcess = True
                    Case "control": Component = True: OffersControls = True
                    Case Else: Warning Path, i, "unknown Type " & Unquote(value) & ": this makes an ordinary program"
                    End Select
                End If
            Case "threadperobject"
                If Not IsLibrary Then If Val(value) <> 0 Then Warning Path, i, "ThreadPerObject is not possible yet: all objects are made on the program's first thread"
            Case "maxnumberofthreads"
                If Not IsLibrary Then If Val(value) > 1 Then Warning Path, i, "MaxNumberOfThreads is not possible yet: all objects are made on the program's first thread"
            Case "reference"
                If Not IsLibrary Then
                    If RefCount > UBound(mRef) Then ReDim Preserve mRef(0 To RefCount * 2): ReDim Preserve mRefPlace(0 To RefCount * 2)
                    mRef(RefCount) = value
                    mRefPlace(RefCount) = Path & "(" & CStr(i + 1) & "): warning: "
                    RefCount = RefCount + 1
                End If
            Case "object"
                If Not IsLibrary Then AddHost value, Path, i + 1
            Case "name"
                If Not IsLibrary Then Name = Unquote(value)
            Case "console"
                If Not IsLibrary Then
                    Console = (LCase$(Unquote(value)) = "yes")
                    If Not Console And LCase$(Unquote(value)) <> "no" Then Fault Path, i, "Console takes Yes (a console program) or No (a windowed one), not " & Unquote(value)
                End If
            Case "bare"
                If Not IsLibrary Then
                    Bare = (LCase$(Unquote(value)) = "yes")
                    If Not Bare And LCase$(Unquote(value)) <> "no" Then Fault Path, i, "Bare takes Yes (a program without an operating system) or No, not " & Unquote(value)
                End If
            Case "address"
                If Not IsLibrary Then
                    Address = LinkAddress(Unquote(value))
                    If Address = "" Then Fault Path, i, ADDRESS_RULE & ", not " & Unquote(value)
                End If
            Case "startup"
                ' Main is the only start of a program (owner, 2026-12-26)
                value = Unquote(value)
                If Not IsLibrary And value <> "" And LCase$(value) <> "sub main" And LCase$(value) <> "(none)" Then
                    Fault Path, i, "a program starts in Sub Main, not in " & value & ": write Startup=""Sub Main"" and, in a module, " & _
                        "Sub Main with the lines " & value & ".Show and End Sub"
                End If
            Case "compatiblemode": If Not IsLibrary Then OlderMode = Val(Unquote(value))
            Case "compatibleexe32"
                If Not IsLibrary Then
                    OlderPath = PathFrom(Unquote(value), folder)
                    OlderPlace = Path & "(" & CStr(i + 1) & ")"
                End If
            Case "title": Title = Unquote(value)
            Case "description": If Not IsLibrary Then Description = Unquote(value)
            Case "resfile32"
                fp = Unquote(value)
                If fp = "" Then Fault Path, i, "ResFile32 names no file"
                If PathSeparator() = "/" Then fp = Replace(fp, "\", "/")
                If Not IsAbsolute(fp) Then fp = folder & PathSeparator() & fp
                If Not IsLibrary Then ResPath = fp: ResLine = i + 1
            Case "library"
                If Not IsLibrary Then
                    LibraryPath = PathFrom(Unquote(value), folder)
                    LibraryPlace = Path & "(" & CStr(i + 1) & ")"
                End If
            Case "librarycopy"
                If Not IsLibrary Then AddCopy Path, i, value, folder
            Case "iconform": IconForm = Unquote(value)
            Case "helpfile": HelpFile = Unquote(value)
            Case "exename32": ExeName = Unquote(value)
            Case "path32": outFolder = Unquote(value)
            Case "unattended": Unattended = (Val(value) <> 0)
            Case "majorver": Major = VersionPart(Path, i, value): HasVersion = True
            Case "minorver": Minor = VersionPart(Path, i, value): HasVersion = True
            Case "revisionver": Revision = VersionPart(Path, i, value): HasVersion = True
            Case "versioncomments": Comments = Unquote(value): HasVersion = True
            Case "versioncompanyname": CompanyName = Unquote(value): HasVersion = True
            Case "versionfiledescription": FileDescription = Unquote(value): HasVersion = True
            Case "versionlegalcopyright": LegalCopyright = Unquote(value): HasVersion = True
            Case "versionlegaltrademarks": LegalTrademarks = Unquote(value): HasVersion = True
            Case "versionproductname": ProductName = Unquote(value): HasVersion = True
            Case "condcomp"
                If Not IsLibrary Then CondComp = Unquote(value)
            Case "internal"
                internalList = internalList & "," & LCase$(Replace(Unquote(value), " ", "")) & ","
            Case Else
                If section <> "" And Not IsLibrary Then Warning Path, i, "UBE has no line " & Trim$(Left$(ln, InStr(ln, "=") - 1)) & "= in a project file"
            End Select
        End If
    Next
    If internalList <> "" Then
        For i = first To mCount - 1
            If InStr(internalList, "," & LCase$(mModName(i)) & ",") > 0 Then mModInternal(i) = True
        Next
    End If
    If ExeName <> "" And Not IsLibrary Then
        If PathSeparator() = "/" Then outFolder = Replace(outFolder, "\", "/")
        If outFolder <> "" Then
            If Not IsAbsolute(outFolder) Then outFolder = folder & PathSeparator() & outFolder
        Else
            outFolder = folder
        End If
        ExeName = outFolder & PathSeparator() & ExeName
    End If
End Function

' The folder of a standard library as it is written, / or \ on every system; one without a whole path starts from Base. "" stays "".
Public Function PathFrom(ByVal Written As String, ByVal Base As String) As String
    Written = Trim$(Written)
    If Written = "" Then Exit Function
    If PathSeparator() = "/" Then Written = Replace(Written, "\", "/") Else Written = Replace(Written, "/", "\")
    Do While Len(Written) > 1 And Right$(Written, 1) = PathSeparator() And Mid$(Written, Len(Written) - 1, 1) <> ":"
        Written = Left$(Written, Len(Written) - 1)
    Loop
    If Base <> "" And Not IsAbsolute(Written) Then Written = Base & PathSeparator() & Written
    PathFrom = Written
End Function

' LibraryCopy=win-lib/Desktop.bas; MyDesktop.bas
Private Sub AddCopy(ByVal Path As String, ByVal Index As Long, ByVal Value As String, ByVal Folder As String)
    Dim k As Long, from As String, own As String
    k = InStr(Value, ";")
    If k > 0 Then
        from = Replace(Unquote(Trim$(Left$(Value, k - 1))), "\", "/")
        own = Unquote(Trim$(Mid$(Value, k + 1)))
    End If
    If from = "" Or own = "" Then Fault Path, Index, "LibraryCopy names a file of the library and the project's file with changed procedures of it: LibraryCopy=Strings.bas; Strings.bas": Exit Sub
    own = PathFrom(own, Folder)
    If Not SourceThere(own) Then Fault Path, Index, "the file " & own & " was not found": Exit Sub
    For k = 0 To CopyCount - 1
        If LCase$(mCopyFrom(k)) = LCase$(from) Then Fault Path, Index, "there is another LibraryCopy= line for " & from: Exit Sub
    Next
    ReDim Preserve mCopyFrom(0 To CopyCount): ReDim Preserve mCopyTo(0 To CopyCount): ReDim Preserve mCopyPlace(0 To CopyCount)
    mCopyFrom(CopyCount) = from
    mCopyTo(CopyCount) = own
    mCopyPlace(CopyCount) = Path & "(" & CStr(Index + 1) & ")"
    CopyCount = CopyCount + 1
End Sub

Private Sub Warning(ByVal Path As String, ByVal Index As Long, ByVal Text As String)
    Warnings = Warnings & Path & "(" & CStr(Index + 1) & "): warning: " & Text & vbLf
End Sub

Private Sub Fault(ByVal Path As String, ByVal Index As Long, ByVal Text As String)
    Faults = Faults & Path & "(" & CStr(Index + 1) & "): error: " & Text & vbLf
End Sub

' A number of the version, 0 to 32767 (VB6's own box takes 0 to 9999).
Private Function VersionPart(ByVal Path As String, ByVal Index As Long, ByVal Value As String) As Long
    Dim d As Double
    d = Val(Value)
    If d < 0 Or d > 32767 Or d <> Int(d) Then Fault Path, Index, "a number of the version is 0 to 32767" Else VersionPart = d
End Function

Private Function Unquote(ByVal s As String) As String
    If Len(s) >= 2 And Left$(s, 1) = """" And Right$(s, 1) = """" Then s = Replace(Mid$(s, 2, Len(s) - 2), """""", """")
    Unquote = s
End Function

Public Function FolderOf(ByVal Path As String) As String
    Dim p As Long
    p = InStrRev(Path, "\")
    If InStrRev(Path, "/") > p Then p = InStrRev(Path, "/")
    If p = 0 Then FolderOf = "." Else FolderOf = Left$(Path, p - 1)
End Function

Private Function IsAbsolute(ByVal Path As String) As Boolean
    IsAbsolute = (Mid$(Path, 2, 1) = ":") Or (Left$(Path, 1) = "\") Or (Left$(Path, 1) = "/")
End Function
