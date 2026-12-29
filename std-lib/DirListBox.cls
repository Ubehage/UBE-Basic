VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DirListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's DirListBox (vb6-lang/22-controls-b.md "DirListBox.Path and the tree"): the folders from the root down to Path, and those in it.
' Windows' list has them all; for a program the folder Path is number -1, those above it -2 and so on, those in it 0 and up.
Option Explicit
Inherits BoxList
Hides AddItem RemoveItem Clear ItemData NewIndex RightToLeft DblClick

Public Event Change()

Private mPath As String
Private mAbove As Long            ' how many items are Path and the folders above it

Friend Sub Reset()
    ResetBox
    mPath = "": mAbove = 0
End Sub

' Dragged is the folder.
Friend Sub HoldItems(Texts() As String, ByRef Held As Variant)
    Texts(0) = PathOf(Current())
    Held = Texts
End Sub

Friend Property Get LeastRow() As Long
    LeastRow = 15
End Property

Friend Property Get LeastEdge() As Long
    LeastEdge = 6
End Property

Friend Sub Build()
    MakeBox 256, True                              ' LBS_NOINTEGRALHEIGHT: its rows are counted here (LeastEdge)
    mPath = FolderFrom("", SysFullPath("."))
    ReadFolders
End Sub

Private Sub ReadFolders()
    Dim names() As String, n As Long, i As Long, root As String, p() As String, m As String
    m = SysPathMark()
    Win32.SendMessageW Handle, 11, 0, 0            ' WM_SETREDRAW
    Ask &H184, 0, 0
    root = RootOf(mPath)
    PutItem root, -1
    mAbove = 1
    If Len(mPath) > Len(root) Then
        p = Split(Mid$(mPath, Len(root) + 1), m)
        For i = 0 To UBound(p)
            PutItem p(i), -1
            mAbove = mAbove + 1
        Next
    End If
    n = SubFolders(mPath, names)
    For i = 0 To n - 1
        PutItem names(i), -1
    Next
    Ask &H186, mAbove - 1, 0
    Win32.SendMessageW Handle, 11, 1, 0
    Win32.InvalidateRect Handle, 0, 1
End Sub

' The whole path of an item, by its place in Windows' list.
Private Function PathOf(ByVal Row As Long) As String
    Dim i As Long, m As String
    If Row < 0 Or Row >= Ask(&H18B, 0, 0) Then Exit Function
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

Friend Sub DrawFace(ByVal Dc As LongLong, ByVal State As Long, ByVal Item As Long, ByVal Place As LongLong)
    Dim r(0 To 3) As Long, x As Long
    If Item < 0 Then Exit Sub
    MemCopy VarPtr(r(0)), Place, 16
    If Item < mAbove Then x = 3 * Item Else x = 3 * mAbove
    DrawItem Dc, r, r(0) + x + 21, ItemText(Item), (State And 1) <> 0, False
    FolderIcon Dc, r(0) + x + 3, r(1) + (r(3) - r(1) - 13) \ 2, Item < mAbove
    If (State And 16) <> 0 Then DrawFocus Dc, r
End Sub

' Twice on a folder opens it.
Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim i As Long
    If Msg <> 515 Then OnMessage = ListMessage(Msg, W, L, Result): Exit Function
    i = ItemAt(L)
    OnMessage = True
    If NativeMessage(513, W, L, Result) Then Exit Function
    If i >= 0 Then Path = PathOf(i)
End Function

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
    ListCount = CountNow() - mAbove
End Property

Public Property Get ListIndex() As Long
    Ready
    ListIndex = Current() - mAbove
End Property

Public Property Let ListIndex(ByVal NewIndex As Long)
    Ready
    If NewIndex >= CountNow() - mAbove Then RaiseNumber 380
    If NewIndex < -mAbove Or NewIndex + mAbove = Current() Then Exit Property
    MakeCurrent NewIndex + mAbove
    Picked
End Property

Public Property Get TopIndex() As Long
    Ready
    TopIndex = TopNow() - mAbove
End Property

Public Property Let TopIndex(ByVal NewTop As Long)
    Dim was As Long
    Ready
    If NewTop < -mAbove Or NewTop >= CountNow() - mAbove Then RaiseNumber 380
    was = TopNow()
    Ask &H197, NewTop + mAbove, 0
    If TopNow() <> was Then RaiseScroll
End Property

' Reads the folders again.
Public Sub Refresh()
    Ready
    ReadFolders
    Win32.UpdateWindow Handle
End Sub
