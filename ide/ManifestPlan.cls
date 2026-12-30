VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ManifestPlan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The lines of a project that make the manifest of its program (compiler/DESIGN.md "The manifest"), and what ManifestBox offers for each. A line is written
' only for a choice that the user changed; the choice that Windows takes by itself has no line.
Option Explicit

Private Const ALL_KEYS As String = "VisualStyles|ExecutionLevel|DpiAwareness|ActiveCodePage|HeapType|LongPathAware|GdiScaling|HighResolutionScrolling|PrinterDriverIsolation|DisableWindowFiltering|UIAccess|Manifest"

Public InProcess As Boolean         ' a DLL or OCX: it has the settings of the program that uses it
Public IsBare As Boolean
Public Folder As String             ' the project's

Private mKey() As String
Private mWas() As String            ' the line in the project, "": there is none
Private mNow() As String
Private mOwnFile As Boolean         ' a file of the user's own is chosen; Value("Manifest") names it, or not yet
Private mResPath As String          ' ResFile32, when that file has a manifest

Public Sub Take(ByVal Project As ProjectDoc)
    Dim k As Long, r As ResourceList, path As String, styled As Boolean
    mKey = Split(ALL_KEYS, "|")
    ReDim mWas(0 To UBound(mKey))
    ReDim mNow(0 To UBound(mKey))
    For k = 0 To UBound(mKey)
        mWas(k) = Project.Setting(mKey(k))
        mNow(k) = mWas(k)
    Next
    mOwnFile = (ChoiceFor("Manifest", Value("Manifest")) = 2)
    Folder = Project.Folder
    IsBare = Project.IsBare
    InProcess = (LCase$(Project.Setting("Type")) = "oledll" Or LCase$(Project.Setting("Type")) = "control")
    mResPath = ""
    path = Project.Setting("ResFile32")
    If path = "" Then Exit Sub
    Set r = New ResourceList
    If r.Load(FullPath(Folder, path)) = "" Then If r.HasManifest(styled) Then mResPath = path
End Sub

Public Function Copy() As ManifestPlan
    Dim p As ManifestPlan
    Set p = New ManifestPlan
    p.Become mKey, mWas, mNow, mOwnFile, mResPath
    p.Folder = Folder: p.IsBare = IsBare: p.InProcess = InProcess
    Set Copy = p
End Function

Public Sub Become(Keys() As String, Was() As String, Now() As String, ByVal OwnFile As Boolean, ByVal ResPath As String)
    mKey = Keys: mWas = Was: mNow = Now: mOwnFile = OwnFile: mResPath = ResPath
End Sub

' True: a line of the project changed.
Public Function PutInto(ByVal Project As ProjectDoc) As Boolean
    Dim k As Long
    For k = 0 To UBound(mKey)
        If mNow(k) <> mWas(k) Then
            If mNow(k) = "" Then Project.RemoveSetting mKey(k) Else Project.PutSetting mKey(k), mNow(k), mKey(k) = "Manifest"
            PutInto = True
        End If
    Next
End Function

Private Function PlaceOf(ByVal Key As String) As Long
    For PlaceOf = 0 To UBound(mKey)
        If mKey(PlaceOf) = Key Then Exit Function
    Next
    Err.Raise 5
End Function

Public Property Get Value(ByVal Key As String) As String
    Value = mNow(PlaceOf(Key))
End Property

Public Property Let Value(ByVal Key As String, ByVal Text As String)
    mNow(PlaceOf(Key)) = Text
End Property

' ---- The choices of a line

' "value=text" for each, the first one without a value: that is what a program has without the line. What the file has and UBE does not know comes last.
Public Function Choices(ByVal Key As String) As String()
    Dim s As String, was As String
    was = mWas(PlaceOf(Key))
    Select Case Key
    Case "VisualStyles"
        If InProcess Then
            s = "=The look of the program that uses it|1=Modern, whatever program uses it|0=Classic, as in VB6"
        Else
            s = "=Modern, like today's programs|0=Classic, as in VB6"
        End If
    Case "ExecutionLevel"
        s = "=Those of the user who starts it|highestAvailable=The highest that this user can have|requireAdministrator=Always those of an administrator"
        If Not KnowsLevel(was) Then s = s & "|" & was & "=" & was
    Case "DpiAwareness"
        s = "=It is sharp on the main screen|unaware=Windows enlarges its windows|perMonitor=It adapts to each screen|perMonitorV2=It adapts to each screen, title bars and dialogs too (Windows 10)"
        ' (`system` is what a program with forms does without the line too: FormData.ScreenDpi)
        If InStr("||unaware|system|permonitor|permonitorv2|", "|" & LCase$(was) & "|") = 0 Then s = s & "|" & was & "=" & was
    Case "Manifest"
        s = "=Made from these settings|none=None|=A file of your own:"
    Case "HeapType"
        s = "=|SegmentHeap="
    Case Else
        s = "=|1="
    End Select
    Choices = Split(s, "|")
End Function

Private Function KnowsLevel(ByVal Text As String) As Boolean
    KnowsLevel = InStr("||asinvoker|highestavailable|requireadministrator|", "|" & LCase$(Text) & "|") > 0
End Function

Private Function ChoiceFor(ByVal Key As String, ByVal Text As String) As Long
    Dim c() As String, k As Long
    c = Choices(Key)
    Select Case Key
    Case "VisualStyles"
        If Text = "" Then Exit Function
        If InProcess Then ChoiceFor = IIf(IsYes(Text), 1, 2) Else ChoiceFor = Abs(Not IsYes(Text))
    Case "Manifest"
        If Text <> "" Then ChoiceFor = IIf(LCase$(Text) = "none", 1, 2)
    Case "ExecutionLevel", "DpiAwareness", "HeapType"
        For k = 1 To UBound(c)
            If LCase$(Text) = LCase$(Left$(c(k), InStr(c(k), "=") - 1)) Then ChoiceFor = k
        Next
    Case Else
        ChoiceFor = Abs(IsYes(Text))
    End Select
End Function

' A line that is on (compiler/ProjectFile.cls TakeYes).
Public Function IsYes(ByVal Text As String) As Boolean
    IsYes = InStr("|1|-1|yes|true|", "|" & LCase$(Text) & "|") > 0
End Function

Public Property Get Choice(ByVal Key As String) As Long
    If Key = "Manifest" And mOwnFile Then Choice = 2 Else Choice = ChoiceFor(Key, mNow(PlaceOf(Key)))
End Property

' (the choice that the project had gives back its line as it was)
Public Property Let Choice(ByVal Key As String, ByVal Index As Long)
    Dim c() As String, k As Long
    If Index = Choice(Key) Then Exit Property
    If Key = "Manifest" Then mOwnFile = (Index = 2)
    k = PlaceOf(Key)
    If Index = ChoiceFor(Key, mWas(k)) Then mNow(k) = mWas(k): Exit Property
    c = Choices(Key)
    mNow(k) = Left$(c(Index), InStr(c(Index), "=") - 1)
End Property

' ActiveCodePage: UTF-8, Legacy or the name of a language.
Public Function IsCodePage(ByVal Text As String) As Boolean
    Dim k As Long
    For k = 1 To Len(Text)
        If Not (Mid$(Text, k, 1) Like "[-A-Za-z0-9]") Then Exit Function
    Next
    IsCodePage = True
End Function

' ---- What has no effect

' The file or the kind of program decides about everything here except the look; about the look too.
Public Property Get OnlyLook() As Boolean
    OnlyLook = InProcess Or Choice("Manifest") <> 0
End Property

Public Property Get LookIsGiven() As Boolean
    LookIsGiven = (Choice("Manifest") = 1)
End Property

' What the user should know about these choices, "": nothing.
Public Function Notice() As String
    Dim path As String, r As ResourceList
    If mResPath <> "" Then
        Notice = "The resource file " & mResPath & " of this project has a manifest. It decides alone: the choices here have no effect."
    ElseIf IsBare Then
        Notice = "A program without an operating system (Bare=Yes) has no manifest: the choices here have no effect."
    ElseIf Choice("Manifest") = 1 Then
        Notice = "Without a manifest the program has the classic look, and Windows treats it as an old program."
    ElseIf Choice("Manifest") = 2 Then
        path = FullPath(Folder, Value("Manifest"))
        Set r = New ResourceList
        If Value("Manifest") = "" Then
        ElseIf Not IsFileThere(path) Then
            Notice = "The file " & Value("Manifest") & " was not found."
        ElseIf r.StyledText(LoadText(path, 0)) Then
            Notice = "The file is used as it is. It asks for the modern look."
        Else
            Notice = "The file is used as it is. It does not ask for the modern look (common controls 6), so the program has the classic one."
        End If
    ElseIf InProcess Then
        Notice = "A DLL or OCX has the settings of the program that uses it. Only its look can be chosen, or a manifest of its own."
    End If
    #If Linux Then
        If Notice = "" Then Notice = "These settings are for Windows. On Linux only the look has an effect."
    #End If
End Function

Private Function IsFileThere(ByVal Path As String) As Boolean
    On Error Resume Next
    IsFileThere = (GetAttr(Path) And vbDirectory) = 0
    If Err.Number <> 0 Then IsFileThere = False
End Function
