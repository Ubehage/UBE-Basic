VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkFileListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "MultiSelect"
' FileListBox: the files in a folder.
Option Explicit
Inherits GtkListBase
Hides AddItem RemoveItem Clear ItemData NewIndex RightToLeft Sorted

Public Event PathChange()
Public Event PatternChange()

Private mPath As String
Private mPattern As String
Private mKinds As Long            ' which files: 1 Normal, 2 ReadOnly, 4 Archive, 8 Hidden, 16 System

Friend Sub Reset()
    ResetList
    mPath = "": mPattern = "*.*": mKinds = 7
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkFileListBox
    CopyList Other
    Set o = Other
    mPattern = o.Pattern: mKinds = o.KindsNow
End Sub

Friend Property Get KindsNow() As Long
    KindsNow = mKinds
End Property

' Dragged are the files.
Friend Sub HoldItems(Texts() As String, ByRef Held As Variant)
    Dim i As Long, p As String
    p = mPath
    If Right$(p, 1) <> SysPathMark() Then p = p & SysPathMark()
    For i = 0 To UBound(Texts): Texts(i) = p & Texts(i): Next
    Held = Texts
End Sub

Friend Sub Build()
    Sorted = True
    PutWidget MakeView(), True
    FitRows
    mPath = FolderFrom("", SysFullPath("."))
    ReadFiles
End Sub

Friend Property Get WholeRows() As Boolean
    WholeRows = True
End Property

Friend Property Get FocusWidget() As LongLong
    FocusWidget = View
End Property

Friend Function BackParts() As String
    BackParts = " listview"
End Function

Private Sub ReadFiles()
    Dim names() As String, n As Long, i As Long
    If Widget = 0 Then Exit Sub
    Hush True
    EmptyList
    n = FolderFiles(mPath, mPattern, mKinds, names)
    For i = 0 To n - 1
        PutItem names(i), -1
    Next
    Hush False
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Path() As String
    Ready
    Path = mPath
End Property

Public Property Let Path(ByVal NewPath As String)
    Dim p As String
    Ready
    p = FolderFrom(mPath, NewPath)
    If p = mPath Then Exit Property
    mPath = p
    ReadFiles
    RaiseEvent PathChange
End Property

' Several patterns stand with ; between them.
Public Property Get Pattern() As String
    Ready
    Pattern = mPattern
End Property

Public Property Let Pattern(ByVal NewPattern As String)
    Ready
    If NewPattern = "" Or NewPattern = mPattern Then Exit Property
    If InStr(";" & NewPattern & ";", ";;") > 0 Then RaiseNumber 380
    mPattern = NewPattern
    If IsRaw Then Exit Property
    ReadFiles
    RaiseEvent PatternChange
End Property

' The chosen file. A program may also set another folder and another pattern with it.
Public Property Get FileName() As String
Attribute FileName.VB_UserMemId = 0
    Ready
    FileName = ItemText(Current())
End Property

Public Property Let FileName(ByVal NewName As String)
    Dim i As LongLong, k As LongLong, p As String, nm As String, s As String, a As Long
    Ready
    i = InStrRev(NewName, SysPathMark())
    k = InStrRev(NewName, "/")
    If k > i Then i = k
    If i = 0 And SysPathMark() = "\" And Mid$(NewName, 2, 1) = ":" Then i = 2
    nm = Mid$(NewName, i + 1)
    p = mPath
    If i > 0 Then p = FolderFrom(mPath, Strings.Left$(NewName, i))
    If nm <> "" And Not HasWildcard(nm) Then
        If Not SysPathName(p & SysPathMark() & nm, s, a) Then RaiseNumber 53
        If (a And 16) <> 0 Then p = FolderFrom(p, nm): nm = ""
    End If
    If p <> mPath Then
        mPath = p
        ReadFiles
        RaiseEvent PathChange
    End If
    If nm = "" Or Widget = 0 Then Exit Property
    Pattern = nm
    If Not HasWildcard(nm) And CountNow > 0 Then MakeCurrent 0
End Property

Public Property Get List(ByVal Index As Long) As String
    Ready
    List = ItemText(Index)
End Property

Public Property Get Selected(ByVal Index As Long) As Boolean
    Ready
    If Index < 0 Or Index >= CountNow Then RaiseNumber 381
    Selected = IsChosen(Index)
End Property

Public Property Let Selected(ByVal Index As Long, ByVal NewSelected As Boolean)
    Ready
    If Index < 0 Or Index >= CountNow Then RaiseNumber 381
    If IsChosen(Index) = NewSelected Then Exit Property
    ChooseOne Index, NewSelected
    RaiseClick
End Property

Public Property Get MultiSelect() As Integer
    Ready
    MultiSelect = OwnKind
End Property

Friend Function TakeDesign(ByVal Name As String, ByRef Value As Variant) As Boolean
    If Name = "multiselect" Then MultiSelect = Value: TakeDesign = True Else TakeDesign = ListDesign(Name, Value)
End Function

Friend Property Let MultiSelect(ByVal NewKind As Integer)
    OwnKind = NewKind
End Property

Private Sub SetKind(ByVal Bit As Long, ByVal Yes As Boolean)
    Dim k As Long
    Ready
    k = (mKinds And Not Bit) Or IIf(Yes, Bit, 0)
    If k = mKinds Then Exit Sub
    mKinds = k
    ReadFiles
End Sub

Public Property Get Normal() As Boolean
    Ready
    Normal = (mKinds And 1) <> 0
End Property

Public Property Let Normal(ByVal NewValue As Boolean)
    SetKind 1, NewValue
End Property

Public Property Get ReadOnly() As Boolean
    Ready
    ReadOnly = (mKinds And 2) <> 0
End Property

Public Property Let ReadOnly(ByVal NewValue As Boolean)
    SetKind 2, NewValue
End Property

Public Property Get Archive() As Boolean
    Ready
    Archive = (mKinds And 4) <> 0
End Property

Public Property Let Archive(ByVal NewValue As Boolean)
    SetKind 4, NewValue
End Property

Public Property Get Hidden() As Boolean
    Ready
    Hidden = (mKinds And 8) <> 0
End Property

Public Property Let Hidden(ByVal NewValue As Boolean)
    SetKind 8, NewValue
End Property

Public Property Get System() As Boolean
    Ready
    System = (mKinds And 16) <> 0
End Property

Public Property Let System(ByVal NewValue As Boolean)
    SetKind 16, NewValue
End Property

' Reads the files again.
Public Sub Refresh()
    Ready
    ReadFiles
End Sub
