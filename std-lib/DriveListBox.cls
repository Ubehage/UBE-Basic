VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DriveListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's DriveListBox (vb6-lang/22-controls-b.md "Drive"): the drives of the PC, each with its icon.
Option Explicit
Inherits DropList
Hides OLEDragMode
Hides AddItem RemoveItem Clear ItemData NewIndex RightToLeft Click DblClick

Public Event Change()

Private mAt As Long               ' the item that Drive is

Friend Sub Reset()
    ResetList
    mAt = -1
End Sub

Friend Sub StartSize()
    StartAs 1200, 315
End Sub

Friend Sub Build()
    MakeDrop 3, 0, "", 15
    ReadDrives SysFullPath(".")
End Sub

' Fills the list; the drive that Path is on is the chosen one.
Private Sub ReadDrives(ByVal Path As String)
    Dim names() As String, kinds() As Long, n As Long, i As Long
    n = SysDriveList(names, kinds)
    Ask &H184, 0, 0
    For i = 0 To n - 1
        Ask &H19A, PutItem(names(i), -1), kinds(i)
    Next
    mAt = ItemOf(Path)
    If mAt < 0 And n > 0 Then mAt = 0
    MakeCurrent mAt
End Sub

Private Function ItemOf(ByVal Path As String) As Long
    Dim i As Long, k As Long, best As Long
    ItemOf = -1
    For i = 0 To CountNow() - 1
        k = SysDriveFits(ItemText(i), Path)
        If k > best Then best = k: ItemOf = i
    Next
End Function

Friend Sub DrawFace(ByVal Dc As LongLong, ByVal State As Long, ByVal Item As Long, ByVal Place As LongLong)
    Dim r(0 To 3) As Long
    If Item < 0 Then Exit Sub
    MemCopy VarPtr(r(0)), Place, 16
    DrawItem Dc, r, r(0) + 22, ItemText(Item), (State And 1) <> 0, False
    DriveIcon Dc, r(0) + 3, r(1) + (r(3) - r(1) - 13) \ 2, Ask(&H199, Item, 0)
    If (State And 16) <> 0 Then DrawFocus Dc, r
End Sub

' While the list is open nothing is decided.
Friend Sub Picked()
    AllSettled
End Sub

Friend Sub AllSettled()
    If IsDown() Or Current() = mAt Then Exit Sub
    mAt = Current()
    RaiseEvent Change
End Sub

Friend Sub GivenUp(ByVal Was As Long)
    MakeCurrent Was
End Sub

' ---------------------------------------------------------------- the members

' As it stands in the list; of what a program sets only the letter counts, on Linux what it is on.
Public Property Get Drive() As String
Attribute Drive.VB_UserMemId = 0
    Ready
    Drive = ItemText(Current())
End Property

Public Property Let Drive(ByVal NewDrive As String)
    Dim i As Long
    Ready
    If NewDrive = "" Then RaiseNumber 380
    i = ItemOf(NewDrive)
    If i < 0 Then RaiseNumber 68
    ListIndex = i
End Property

Public Property Get List(ByVal Index As Long) As String
    Ready
    List = ItemText(Index)
End Property

' Reads the drives again.
Public Sub Refresh()
    Ready
    ReadDrives ItemText(Current())
    Win32.InvalidateRect Handle, 0, 1
    Win32.UpdateWindow Handle
End Sub
