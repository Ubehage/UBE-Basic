VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkDriveListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' DriveListBox: the drives of the PC, each with its icon.
Option Explicit
Inherits GtkListBase
Hides OLEDragMode
Hides AddItem RemoveItem Clear ItemData NewIndex RightToLeft Click DblClick Scroll TopIndex Sorted

Public Event Change()

Private mAt As Long               ' the item that Drive is

Friend Sub Reset()
    ResetList
    mAt = -1
End Sub

Friend Sub StartSize()
    StartAs 1200, 420
End Sub

Friend Sub Build()
    Dim w As LongLong, f As LongLong
    If TwipsHeight = 0 Then PutHigh 420
    w = gtk_drop_down_new(MakeModel(), 0)
    f = MakeRows()
    gtk_drop_down_set_factory w, f
    g_object_unref f
    PutWidget w, True
    OpensIn = PartIn(w, gtk_popover_get_type())
    ReadDrives SysFullPath(".")
    Listen w, "notify::selected", ObjPtr(Me), sgSelected, 1
End Sub

Friend Property Get HasIcons() As Boolean
    HasIcons = True
End Property

Friend Sub IconFor(ByVal At As Long, ByRef Icon As Long, ByRef Inset As Long)
    Icon = 1 + DataAt(At)
End Sub

Friend Function BackParts() As String
    BackParts = " > button"
End Function

' Fills the list; the drive that Path is on is the chosen one.
Private Sub ReadDrives(ByVal Path As String)
    Dim names() As String, kinds() As Long, n As Long, i As Long
    n = SysDriveList(names, kinds)
    Hush True
    EmptyList
    For i = 0 To n - 1
        DataAt(PutItem(names(i), -1)) = kinds(i)
    Next
    mAt = ItemOf(Path)
    If mAt < 0 And n > 0 Then mAt = 0
    MakeCurrent mAt
    Hush False
End Sub

Private Function ItemOf(ByVal Path As String) As Long
    Dim i As Long, k As Long, best As Long
    ItemOf = -1
    For i = 0 To CountNow - 1
        k = SysDriveFits(ItemText(i), Path)
        If k > best Then best = k: ItemOf = i
    Next
End Function

Friend Sub Picked()
    If Current() = mAt Then Exit Sub
    mAt = Current()
    RaiseEvent Change
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    If What = sgSelected Then
        If Not IsHushed Then Picked
        Exit Function
    End If
    Signal = ListSignal(What, A, B, C, X, Y)
    If What = sgKeyDown And Signal = 0 And Widget <> 0 Then If ListKey(KeyCodeOf(A, B), ShiftIn(C), gdk_keyval_to_unicode(A)) Then Signal = 1
End Function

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
End Sub
