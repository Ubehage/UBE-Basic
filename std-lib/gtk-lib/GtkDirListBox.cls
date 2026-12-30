VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkDirListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' DirListBox: the folders from the root down to Path, and those in it. The list has them all; for a program the folder Path is number -1, those above it
' -2 and so on, those in it 0 and up.
Option Explicit
Inherits GtkListBase
Hides AddItem RemoveItem Clear ItemData NewIndex RightToLeft DblClick Sorted

Public Event Change()

Private mPath As String
Private mAbove As Long            ' how many items are Path and the folders above it

Friend Sub Reset()
    ResetList
    mPath = "": mAbove = 0
End Sub

' Dragged is the folder.
Friend Sub HoldItems(Texts() As String, ByRef Held As Variant)
    Texts(0) = PathOf(Current())
    Held = Texts
End Sub

Friend Sub Build()
    PutWidget MakeView(), True
    FitRows
    mPath = FolderFrom("", SysFullPath("."))
    ReadFolders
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

Friend Property Get HasIcons() As Boolean
    HasIcons = True
End Property

Friend Sub IconFor(ByVal At As Long, ByRef Icon As Long, ByRef Inset As Long)
    Icon = IIf(At < mAbove, 2, 1)
    Inset = 6 * IIf(At < mAbove, At, mAbove)
End Sub

Private Sub ReadFolders()
    Dim names() As String, n As Long, i As Long, root As String, p() As String
    Hush True
    EmptyList
    root = RootOf(mPath)
    PutItem root, -1
    mAbove = 1
    If Len(mPath) > Len(root) Then
        p = Split(Mid$(mPath, Len(root) + 1), SysPathMark())
        For i = 0 To UBound(p)
            PutItem p(i), -1
            mAbove = mAbove + 1
        Next
    End If
    n = SubFolders(mPath, names)
    For i = 0 To n - 1
        PutItem names(i), -1
    Next
    MakeCurrent mAbove - 1
    Hush False
End Sub

' The whole path of an item, by its place in the list.
Private Function PathOf(ByVal Row As Long) As String
    Dim i As Long, m As String
    If Row < 0 Or Row >= CountNow Then Exit Function
    m = SysPathMark()
    If Row >= mAbove Then
        PathOf = mPath
        If Right$(PathOf, 1) <> m Then PathOf = PathOf & m
        PathOf = PathOf & ItemText(Row)
    ElseIf Row = mAbove - 1 Then
        PathOf = mPath
    Else
        PathOf = ItemText(0)
        For i = 1 To Row
            If i > 1 Then PathOf = PathOf & m
            PathOf = PathOf & ItemText(i)
        Next
    End If
End Function

' Twice on a folder opens it.
Friend Sub DoubleClicked()
    If Current() >= 0 Then Path = PathOf(Current())
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Path() As String
Attribute Path.VB_UserMemId = 0
    Ready
    Path = mPath
End Property

Public Property Let Path(ByVal NewPath As String)
    Dim p As String
    Ready
    p = FolderFrom(mPath, NewPath)
    If p = mPath Then Exit Property
    mPath = p
    ReadFolders
    RaiseEvent Change
End Property

Public Property Get List(ByVal Index As Long) As String
    Ready
    List = PathOf(Index + mAbove)
End Property

' How many folders are in Path.
Public Property Get ListCount() As Long
    Ready
    ListCount = CountNow - mAbove
End Property

Public Property Get ListIndex() As Long
    Ready
    ListIndex = Current() - mAbove
End Property

Public Property Let ListIndex(ByVal NewIndex As Long)
    Ready
    If NewIndex >= CountNow - mAbove Then RaiseNumber 380
    If NewIndex < -mAbove Or NewIndex + mAbove = Current() Then Exit Property
    MakeCurrent NewIndex + mAbove
    Picked
End Property

Public Property Get TopIndex() As Long
    Ready
    TopIndex = TopNow() - mAbove
End Property

Public Property Let TopIndex(ByVal NewTop As Long)
    Ready
    If NewTop < -mAbove Or NewTop >= CountNow - mAbove Then RaiseNumber 380
    PutTop NewTop + mAbove
End Property

' Reads the folders again.
Public Sub Refresh()
    Ready
    ReadFolders
End Sub
