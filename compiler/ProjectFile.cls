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
Private mPerObject As Boolean     ' ThreadPerObject=, MaxNumberOfThreads= and Type=OleExe (ServerThreads)
Private mMostThreads As Long
Private mOleExe As Boolean
Private mApartment As Boolean     ' not ThreadingModel=0 (ThreadsApart)
Public Component As Boolean      ' Type=OleDll: a library whose Public classes others use
Public OffersControls As Boolean ' Type=Control: such a library, whose Public UserControls others put on their forms (Component too)
Public Licensed As Boolean       ' RequireLicenseKey=1 with Type=Control: whoever makes one of its controls needs the key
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
Public IconPath As String         ' the file of a single .bas file's #Set ICON, as written, and its line
Public IconLine As Long
Public CopyCount As Long         ' the LibraryCopy= lines: the library's file, the project's, and the place of the line
Private mCopyFrom() As String
Private mCopyTo() As String
Private mCopyPlace() As String
Public OlderPath As String       ' CompatibleEXE32=: the older component whose numbers this one keeps, "": there is none,
Public OlderPlace As String      ' the line that names it: "file(line)",
Public OlderMode As Long         ' and CompatibleMode=: 1 its library's and classes', 2 so that programs made for it go on running
Public VisualStyles As Boolean   ' the controls have the look of today's Windows (VisualStyles=0: the classic one; Driver, ResFile)
Public StylesAsked As Boolean    ' there is a line VisualStyles=
Public GtkControls As Boolean    ' GtkControls=1: the program has forms and controls that GTK draws (std-lib/gtk-lib is part of it)
Public ManifestPath As String    ' Manifest=file: the program's manifest; "none": it has none
Private mManName(0 To 15) As String, mManValue(0 To 15) As String, mManCount As Long     ' the other lines of the manifest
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

Private mInternal As String       ' of the project file that is read: the modules of its Internal= and its Path32=
Private mOutFolder As String

Private Sub Class_Initialize()
    VisualStyles = True
    mApartment = True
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
' On which threads an ActiveX EXE makes the objects that others ask for: -1 each on a new one, 2 and more so many threads take turns, 0 all
' on the program's first. VB6 writes these lines for every project; they mean something for Type=OleExe only.
Public Property Get ServerThreads() As Long
    If Not mOleExe Then Exit Property
    If mPerObject Then ServerThreads = -1 Else ServerThreads = mMostThreads
End Property

' Each thread has its own copy of the module variables: such an ActiveX EXE, and a library (ActiveX DLL or control), unless it says ThreadingModel=0, which VB6 writes for
' "Single Threaded".
Public Property Get ThreadsApart() As Boolean
    ThreadsApart = (ServerThreads <> 0) Or (mApartment And Component And Not OutOfProcess)
End Property

' Title= HelpFile= Startup= ExeName32= Path32= Unattended= MajorVer= MinorVer= RevisionVer= Version...=
' Form=path, UserControl=path, PropertyPage=path, UserDocument=path (the name is in the file)   ResFile32="file.res" (of two such lines the last counts, as in VB6)
' Library=folder (UBE: the standard library for this project)
' LibraryCopy=Strings.bas; Strings.bas (UBE: the library's file, and the project's with changed procedures of it)
' CompatibleEXE32="old.dll"   CompatibleMode="0", "1" or "2" (a component: compiler/DESIGN.md)
' Bare=Yes   Address=&H100000 (UBE: a program without an operating system)
' VisualStyles=0 (UBE: Windows' controls with the classic look, and not the present one), and the other lines of the manifest (ManifestSetting)
' GtkControls=1 (UBE: forms and controls that GTK draws)
' Internal=Mod1,Mod2 (UBE: modules whose public names only std-lib sees). Other lines (VB6's own) are
' skipped.
Public Function Load(ByVal Path As String, ByVal IsLibrary As Boolean) As String
    Dim text As String, lines() As String, i As Long, ln As String
    Dim folder As String, p As Long, first As Long, section As String
    mInternal = "": mOutFolder = ""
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
            Load = TakeLine(Path, i, Trim$(Left$(ln, p - 1)), Trim$(Mid$(ln, p + 1)), folder, IsLibrary, section <> "")
            If Load <> "" Then Exit Function
        End If
    Next
    EndLines Path, folder, first, IsLibrary
End Function

' The line Name=Value, number Index + 1 of the project file Path in Folder; InUbe: it is in the section [UBE].
' Returns "", or an error message that ends the reading.
Private Function TakeLine(ByVal Path As String, ByVal Index As Long, ByVal Name As String, ByVal Value As String, ByVal Folder As String, _
    ByVal IsLibrary As Boolean, ByVal InUbe As Boolean) As String
    Dim key As String, nm As String, fp As String, p As Long
    key = LCase$(Name)
    Select Case key
    Case "module", "class"
        p = InStr(Value, ";")
        If p = 0 Then TakeLine = Path & ": a " & key & "= line needs ""Name; file""": Exit Function
        nm = Trim$(Left$(Value, p - 1))
        fp = Trim$(Mid$(Value, p + 1))
        ' a project file's folders are written with "\" (as VB6 writes them); Linux needs "/"
        If PathSeparator() = "/" Then fp = Replace(fp, "\", "/")
        If Not IsAbsolute(fp) Then fp = Folder & PathSeparator() & fp
        AddModule nm, fp, IsLibrary, False, (key = "class")
    Case "form", "usercontrol", "propertypage", "userdocument"
        fp = Value
        If PathSeparator() = "/" Then fp = Replace(fp, "\", "/")
        If Not IsAbsolute(fp) Then fp = Folder & PathSeparator() & fp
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
        TakeLine = Path & ": " & Name & " files are not supported yet"
        Exit Function
    Case "type"
        If Not IsLibrary Then
            Select Case LCase$(Unquote(Value))
            Case "exe"
            Case "oledll": Component = True
            Case "oleexe": Component = True: OutOfProcess = True: mOleExe = True
            Case "control": Component = True: OffersControls = True
            Case Else: Warning Path, Index, "unknown Type " & Unquote(Value) & ": this makes an ordinary program"
            End Select
        End If
    Case "requirelicensekey"
        If Not IsLibrary Then Licensed = TakeYes(Path, Index, Name, Unquote(Value))
    Case "threadperobject"
        If Not IsLibrary Then If Val(Value) <> 0 Then mPerObject = True Else mPerObject = TakeYes(Path, Index, Name, Unquote(Value))
    Case "maxnumberofthreads"
        If Not IsLibrary Then If Val(Value) > 1 And Val(Value) <= 32767 Then mMostThreads = Val(Value) Else mMostThreads = 0
    Case "threadingmodel"
        If Not IsLibrary Then mApartment = (Val(Value) <> 0)
    Case "reference"
        If Not IsLibrary Then
            If RefCount > UBound(mRef) Then ReDim Preserve mRef(0 To RefCount * 2): ReDim Preserve mRefPlace(0 To RefCount * 2)
            mRef(RefCount) = Value
            mRefPlace(RefCount) = Path & "(" & CStr(Index + 1) & "): warning: "
            RefCount = RefCount + 1
        End If
    Case "object"
        If Not IsLibrary Then AddHost Value, Path, Index + 1
    Case "name"
        If Not IsLibrary Then Me.Name = Unquote(Value)
    Case "console"
        If Not IsLibrary Then
            Console = (LCase$(Unquote(Value)) = "yes")
            If Not Console And LCase$(Unquote(Value)) <> "no" Then Fault Path, Index, "Console takes Yes (a console program) or No (a windowed one), not " & Unquote(Value)
        End If
    Case "visualstyles": If Not IsLibrary Then VisualStyles = TakeYes(Path, Index, Name, Unquote(Value)): StylesAsked = True
    Case "gtkcontrols": If Not IsLibrary Then GtkControls = TakeYes(Path, Index, Name, Unquote(Value))
    Case "manifest"
        If Not IsLibrary Then
            ManifestPath = Unquote(Value)
            If LCase$(ManifestPath) <> "none" Then ManifestPath = PathFrom(ManifestPath, Folder)
        End If
    Case "executionlevel", "uiaccess", "dpiawareness", "gdiscaling", "longpathaware", "activecodepage", "heaptype", "highresolutionscrolling", "printerdriverisolation", "disablewindowfiltering"
        If Not IsLibrary Then TakeManifest Path, Index, Name, Unquote(Value)
    Case "bare"
        If Not IsLibrary Then
            Bare = (LCase$(Unquote(Value)) = "yes")
            If Not Bare And LCase$(Unquote(Value)) <> "no" Then Fault Path, Index, "Bare takes Yes (a program without an operating system) or No, not " & Unquote(Value)
        End If
    Case "address"
        If Not IsLibrary Then
            Address = LinkAddress(Unquote(Value))
            If Address = "" Then Fault Path, Index, ADDRESS_RULE & ", not " & Unquote(Value)
        End If
    Case "startup"
        ' Main is the only start of a program (owner, 2026-12-26)
        Value = Unquote(Value)
        If Not IsLibrary And Value <> "" And LCase$(Value) <> "sub main" And LCase$(Value) <> "(none)" Then
            Fault Path, Index, "a program starts in Sub Main, not in " & Value & ": write Startup=""Sub Main"" and, in a module, " & _
                "Sub Main with the lines " & Value & ".Show and End Sub"
        End If
    Case "compatiblemode": If Not IsLibrary Then OlderMode = Val(Unquote(Value))
    Case "compatibleexe32"
        If Not IsLibrary Then
            OlderPath = PathFrom(Unquote(Value), Folder)
            OlderPlace = Path & "(" & CStr(Index + 1) & ")"
        End If
    Case "title": Title = Unquote(Value)
    Case "description": If Not IsLibrary Then Description = Unquote(Value)
    Case "resfile32"
        fp = Unquote(Value)
        If fp = "" Then Fault Path, Index, "ResFile32 names no file"
        If PathSeparator() = "/" Then fp = Replace(fp, "\", "/")
        If Not IsAbsolute(fp) Then fp = Folder & PathSeparator() & fp
        If Not IsLibrary Then ResPath = fp: ResLine = Index + 1
    Case "library"
        If Not IsLibrary Then
            LibraryPath = PathFrom(Unquote(Value), Folder)
            LibraryPlace = Path & "(" & CStr(Index + 1) & ")"
        End If
    Case "librarycopy"
        If Not IsLibrary Then AddCopy Path, Index, Value, Folder
    Case "iconform": IconForm = Unquote(Value)
    Case "helpfile": HelpFile = Unquote(Value)
    Case "exename32": ExeName = Unquote(Value)
    Case "path32": mOutFolder = Unquote(Value)
    Case "unattended": If Val(Value) <> 0 Then Unattended = True Else Unattended = TakeYes(Path, Index, Name, Unquote(Value))
    Case "majorver": Major = VersionPart(Path, Index, Value): HasVersion = True
    Case "minorver": Minor = VersionPart(Path, Index, Value): HasVersion = True
    Case "revisionver": Revision = VersionPart(Path, Index, Value): HasVersion = True
    Case "versioncomments": Comments = Unquote(Value): HasVersion = True
    Case "versioncompanyname": CompanyName = Unquote(Value): HasVersion = True
    Case "versionfiledescription": FileDescription = Unquote(Value): HasVersion = True
    Case "versionlegalcopyright": LegalCopyright = Unquote(Value): HasVersion = True
    Case "versionlegaltrademarks": LegalTrademarks = Unquote(Value): HasVersion = True
    Case "versionproductname": ProductName = Unquote(Value): HasVersion = True
    Case "condcomp"
        If Not IsLibrary Then CondComp = Unquote(Value)
    Case "internal"
        mInternal = mInternal & "," & LCase$(Replace(Unquote(Value), " ", "")) & ","
    Case Else
        If InUbe And Not IsLibrary Then Warning Path, Index, "UBE-Basic has no line " & Name & "= in a project file"
    End Select
End Function

' What the lines together give; First is the first module of this project file.
Private Sub EndLines(ByVal Path As String, ByVal Folder As String, ByVal First As Long, ByVal IsLibrary As Boolean)
    Dim i As Long
    If mInternal <> "" Then
        For i = First To mCount - 1
            If InStr(mInternal, "," & LCase$(mModName(i)) & ",") > 0 Then mModInternal(i) = True
        Next
    End If
    If ExeName <> "" And Not IsLibrary Then
        If PathSeparator() = "/" Then mOutFolder = Replace(mOutFolder, "\", "/")
        If mOutFolder <> "" Then
            If Not IsAbsolute(mOutFolder) Then mOutFolder = Folder & PathSeparator() & mOutFolder
        Else
            mOutFolder = Folder
        End If
        ExeName = mOutFolder & PathSeparator() & ExeName
    End If
End Sub

' ---- #Set lines

' The #Set lines of Module, the program's single .bas file: each counts as the line of a project file that it stands for.
Public Sub TakeSettings(ByVal Module As SourceModule)
    Dim i As Long, folder As String
    mInternal = "": mOutFolder = ""
    folder = FolderOf(Module.FileName)
    For i = 0 To Module.SetCount - 1
        TakeSetting Module.FileName, Module.SetLine(i) - 1, Module.SetName(i), Module.SetValue(i), Module.SetText(i), folder
    Next
    ' a program is no component that others see a description of: it is shown with the file
    If Description <> "" And FileDescription = "" And Not Component Then FileDescription = Description: HasVersion = True
    EndLines Module.FileName, folder, mCount, False
End Sub

' The option -set Name=Value, number Index + 1 of them: it goes over the project's line. Files are found from the current folder.
Public Sub TakeOption(ByVal Index As Long, ByVal Text As String)
    Dim p As Long, nm As String
    p = InStr(Text, "=")
    If p > 0 Then nm = Trim$(Left$(Text, p - 1))
    Select Case Mid$(SettingLine(LCase$(nm)), 2)
    Case "exename32", "path32": Fault "-set", Index, "the output is given as the second file name, not with -set " & nm
    Case Else: TakeSetting "-set", Index, nm, Unquote(Trim$(Mid$(Text, p + 1))), True, ""
    End Select
End Sub

Private Sub TakeSetting(ByVal Path As String, ByVal Index As Long, ByVal Name As String, ByVal Value As String, ByVal IsText As Boolean, ByVal Folder As String)
    Dim line As String, parts() As String, k As Long, msg As String
    Const VERSION_RULE As String = "VERSION takes one to three numbers from 0 to 32767 in quotation marks: #Set VERSION=""2.5.7"""
    line = SettingLine(LCase$(Name))
    Select Case Left$(line, 1)
    Case ""
        Fault Path, Index, "there is no setting " & Name & ": #Set takes the names of the lines in a project file, and ICON, VERSION, COMPANY, COPYRIGHT, " & _
            "TRADEMARKS, PRODUCT, COMMENTS and EXENAME"
        Exit Sub
    Case "-"
        Fault Path, Index, "#Set " & Name & ": a program with more files than this one needs a project file"
        Exit Sub
    Case "0"
        Warning Path, Index, "#Set " & Name & " has no effect in UBE-Basic"
        Exit Sub
    Case "t"
        If Not IsText Then Fault Path, Index, Name & " takes a text in quotation marks": Exit Sub
        Value = """" & Replace(Value, """", """""") & """"
    Case "n"
        Value = Trim$(Value)
        If Not IsWhole(Value) Then Fault Path, Index, Name & " takes a whole number": Exit Sub
    Case "y"
        ' (the project file has -1, 1 or 0 on these lines)
        If LCase$(Value) = "yes" Or LCase$(Value) = "true" Then Value = "-1"
        If LCase$(Value) = "no" Or LCase$(Value) = "false" Then Value = "0"
        If Not IsWhole(Value) Then Fault Path, Index, Name & " takes Yes or No": Exit Sub
    End Select
    line = Mid$(line, 2)
    Select Case line
    Case "icon"
        IconPath = Unquote(Value)
        IconLine = Index + 1
    Case "version"
        If Not IsText Then Fault Path, Index, VERSION_RULE: Exit Sub
        parts = Split(Value & "..", ".")
        If Value = "" Or UBound(parts) > 4 Then Fault Path, Index, VERSION_RULE: Exit Sub
        For k = 0 To UBound(parts)
            ' (those after the text are of the two points)
            If k < UBound(parts) - 1 Then
                If Not IsWhole(parts(k)) Then Fault Path, Index, VERSION_RULE: Exit Sub
                If Val(parts(k)) < 0 Or Val(parts(k)) > 32767 Then Fault Path, Index, VERSION_RULE: Exit Sub
            End If
        Next
        Major = Val(parts(0)): Minor = Val(parts(1)): Revision = Val(parts(2))
        HasVersion = True
    Case "reference", "object", "librarycopy"
        msg = TakeLine(Path, Index, line, Unquote(Value), Folder, False, True)
    Case Else
        msg = TakeLine(Path, Index, IIf(line = LCase$(Name), Name, line), Value, Folder, False, True)
    End Select
    If msg <> "" Then Fault Path, Index, msg
End Sub

' The line of a project file that #Set Name (small letters) stands for, after a letter for its value: t a text, n a whole number, y Yes or No,
' a as the line itself has it. "-": it names a file of a project, "0": VB6's own, which UBE does not need, "": there is none.
Private Function SettingLine(ByVal Name As String) As String
    Select Case Name
    Case "icon", "title", "description", "helpfile", "name", "startup", "library", "librarycopy", "reference", "object", "resfile32", "exename32", "path32", "condcomp", _
        "versioncomments", "versioncompanyname", "versionfiledescription", "versionlegalcopyright", "versionlegaltrademarks", "versionproductname", "compatibleexe32"
        SettingLine = "t" & Name
    Case "comments": SettingLine = "tversioncomments"
    Case "company", "companyname": SettingLine = "tversioncompanyname"
    Case "filedescription": SettingLine = "tversionfiledescription"
    Case "copyright", "legalcopyright": SettingLine = "tversionlegalcopyright"
    Case "trademarks", "legaltrademarks": SettingLine = "tversionlegaltrademarks"
    Case "product", "productname": SettingLine = "tversionproductname"
    Case "exename": SettingLine = "texename32"
    Case "majorver", "minorver", "revisionver", "maxnumberofthreads", "compatiblemode": SettingLine = "n" & Name
    Case "major", "minor", "revision": SettingLine = "n" & Name & "ver"
    Case "unattended", "requirelicensekey", "threadperobject", "visualstyles", "gtkcontrols", "uiaccess", "gdiscaling", "longpathaware", "highresolutionscrolling", "printerdriverisolation", "disablewindowfiltering"
        SettingLine = "y" & Name
    Case "manifest", "executionlevel", "dpiawareness", "activecodepage", "heaptype": SettingLine = "t" & Name
    Case "version", "console", "bare", "address", "type": SettingLine = "a" & Name
    Case "module", "class", "form", "usercontrol", "propertypage", "userdocument", "designer", "iconform": SettingLine = "-"
    Case "autoincrementver", "serversupportfiles", "compilationtype", "optimizationtype", "favorpentiumpro", "codeviewdebuginfo", "noaliasing", "boundscheck", _
        "overflowcheck", "flpointcheck", "fdivcheck", "unroundedfp", "startmode", "retained", "debugstartupoption", "command32", "helpcontextid", _
        "versioncompatible32", "removeunusedcontrolinfo", "usexpstyle"
        SettingLine = "0"
    End Select
End Function

Private Function IsWhole(ByVal Text As String) As Boolean
    Dim k As Long
    If Left$(Text, 1) = "-" Then Text = Mid$(Text, 2)
    If Text = "" Or Len(Text) > 9 Then Exit Function
    For k = 1 To Len(Text)
        If InStr("0123456789", Mid$(Text, k, 1)) = 0 Then Exit Function
    Next
    IsWhole = True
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

' ---- the manifest

' ExecutionLevel=requireAdministrator and the like: the lines have the names of the elements in Windows' manifest.
Private Sub TakeManifest(ByVal Path As String, ByVal Index As Long, ByVal Name As String, ByVal Value As String)
    Dim allowed As String, words() As String, k As Long, found As String
    Select Case LCase$(Name)
    Case "executionlevel": allowed = "asInvoker|highestAvailable|requireAdministrator"
    Case "dpiawareness": allowed = "unaware|system|perMonitor|perMonitorV2"
    Case "heaptype": allowed = "SegmentHeap"
    Case "activecodepage"
        ' (UTF-8, Legacy, or the name of a language, as da-DK)
        If Value = "" Then Fault Path, Index, Name & " takes UTF-8, Legacy or the name of a language, for example da-DK": Exit Sub
        For k = 1 To Len(Value)
            If Not (Mid$(Value, k, 1) Like "[-A-Za-z0-9]") Then Fault Path, Index, Name & " takes UTF-8, Legacy or the name of a language, not " & Value: Exit Sub
        Next
        found = Value
    Case Else
        If TakeYes(Path, Index, Name, Value) Then found = "true"
    End Select
    If allowed <> "" Then
        words = Split(allowed, "|")
        For k = 0 To UBound(words)
            If LCase$(words(k)) = LCase$(Value) Then found = words(k)
        Next
        If found = "" Then Fault Path, Index, Name & " takes " & Replace(allowed, "|", ", ") & ", not " & Value: Exit Sub
    End If
    For k = 0 To mManCount - 1
        If mManName(k) = LCase$(Name) Then mManValue(k) = found: Exit Sub
    Next
    mManName(mManCount) = LCase$(Name)
    mManValue(mManCount) = found
    mManCount = mManCount + 1
End Sub

' A line that is on or off.
Private Function TakeYes(ByVal Path As String, ByVal Index As Long, ByVal Name As String, ByVal Value As String) As Boolean
    Select Case LCase$(Value)
    Case "1", "-1", "yes", "true": TakeYes = True
    Case "0", "no", "false", ""
    Case Else: Fault Path, Index, Name & " takes 0 or 1 (or No, Yes), not " & Value
    End Select
End Function

' What the project says for the line Name (small letters) of the manifest, as the manifest has it; "": nothing.
Public Function ManifestSetting(ByVal Name As String) As String
    Dim k As Long
    For k = 0 To mManCount - 1
        If mManName(k) = Name Then ManifestSetting = mManValue(k)
    Next
End Function

' The project has lines for a manifest that the compiler makes.
Public Property Get HasManifestLines() As Boolean
    Dim k As Long
    For k = 0 To mManCount - 1
        If mManValue(k) <> "" Then HasManifestLines = True
    Next
End Property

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
