VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MenuPane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A menu that is open (MenuBars.bas): the bar, or a popup window.
Option Explicit

Public Menu As MenuData
Public Window As LongLong         ' the popup's window, 0 for the bar
Public Chosen As Long             ' the item under the mouse or reached by keys, -1 for none
Public OpenAt As Long             ' the item whose menu is open, -1 for none
Public Above As MenuPane          ' what it was opened from, Nothing for the first one
Public ByMouse As Boolean         ' the mouse chose it
Public Room As Long               ' how high the part is that shows items
Public Edge As Long               ' from the window's edge to that part
Public Skip As Long               ' how much of the items is above it
Public Stale As Boolean           ' the menu has changed since the items got their places (MenuBars.Settle)

Private Sub Class_Initialize()
    Chosen = -1: OpenAt = -1
End Sub

Public Property Get IsBar() As Boolean
    IsBar = (Window = 0)
End Property

' An item came at the place At (By 1) or went from there (By -1), or is another one now (By 0): the same ones stay chosen and open.
Public Sub Changed(ByVal At As Long, ByVal By As Long)
    Stale = True
    If By > 0 Then
        If Chosen >= At Then Chosen = Chosen + 1
        If OpenAt >= At Then OpenAt = OpenAt + 1
    ElseIf By < 0 Then
        If Chosen = At Then Chosen = -1 Else If Chosen > At Then Chosen = Chosen - 1
        If OpenAt = At Then OpenAt = -1 Else If OpenAt > At Then OpenAt = OpenAt - 1
    End If
End Sub

' The items get at most High pixels; if that is not enough, arrows take a part of it.
Public Sub Fit(ByVal High As Long)
    Dim i As Long, it As MenuItem
    Edge = MenuEdge()
    Room = Menu.High
    If Room <= High Then Skip = 0: Exit Sub
    Edge = Edge + MenuLineHigh() - 2
    High = High - 2 * (MenuLineHigh() - 2)
    Room = 0
    For i = 0 To Menu.Count - 1
        Set it = Menu.Item(i)
        If it.Y + it.High > High Then Exit For
        Room = it.Y + it.High
    Next
    If Skip > Menu.High - Room Then Skip = Menu.High - Room
End Sub

' The items move by one, down with 1, up with -1.
Public Sub Move(ByVal By As Long)
    Dim i As Long
    i = Menu.ItemAt(0, Skip) + By
    If i < 0 Then Exit Sub
    Skip = Menu.Item(i).Y
    If Skip > Menu.High - Room Then Skip = Menu.High - Room
End Sub

' The item At is to be seen.
Public Sub Show(ByVal At As Long)
    Dim it As MenuItem
    Set it = Menu.Item(At)
    If it.Y < Skip Then Skip = it.Y
    If it.Y + it.High > Skip + Room Then Skip = it.Y + it.High - Room
End Sub

' The item at a place of the window, X from the items on, Y from its top; -2 the arrow up, -3 that down, -1 nothing.
Public Function PlaceAt(ByVal X As Long, ByVal Y As Long) As Long
    PlaceAt = -1
    If X < 0 Or X >= Menu.Wide Or Y < MenuEdge() Then Exit Function
    If Y < Edge Then
        PlaceAt = -2
    ElseIf Y < Edge + Room Then
        PlaceAt = Menu.ItemAt(X, Y - Edge + Skip)
    ElseIf Y < 2 * Edge + Room - MenuEdge() Then
        PlaceAt = -3
    End If
End Function
