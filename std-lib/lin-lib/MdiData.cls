VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MdiData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An MDI client window (MdiClient.bas): its children and what it remembers. The window holds its address.
Option Explicit

Public Client As LongLong
Public Frame As LongLong
Public Active As LongLong         ' the active child, 0 for none
Public Title As String            ' the frame's own title, without that of a maximized child
Public Menu As LongLong           ' the frame's menu
Public ListMenu As LongLong       ' the menu that lists the children
Public FirstId As Long
Public Listed As Long             ' how many items of that menu are the list's
Public Turn As Long               ' the next place without one of its own
Public HasBars As Boolean         ' it may show scroll bars
Public TakesAll As Boolean        ' MDIS_ALLCHILDSTYLES
Public IsBusy As Boolean          ' it changes the active child itself
Public BarOf As LongLong          ' the child whose buttons are in the frame's menu
Public Waits As Boolean           ' the scroll bars are to be worked out
Private mKids() As MdiKid
Private mCount As Long

Private Sub Class_Initialize()
    ReDim mKids(0 To 7)
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Kid(ByVal At As Long) As MdiKid
    Set Kid = mKids(At)
End Property

Public Function KidOf(ByVal hWnd As LongLong) As MdiKid
    Dim i As Long
    For i = 0 To mCount - 1
        If mKids(i).Window = hWnd Then Set KidOf = mKids(i): Exit Function
    Next
End Function

Public Function Add(ByVal hWnd As LongLong) As MdiKid
    If mCount > UBound(mKids) Then ReDim Preserve mKids(0 To mCount * 2)
    Set Add = New MdiKid
    Add.Window = hWnd
    Set mKids(mCount) = Add
    mCount = mCount + 1
End Function

' The child at A comes before the one at B, which is not after it.
Public Sub MoveKid(ByVal A As Long, ByVal B As Long)
    Dim k As MdiKid, i As Long
    Set k = mKids(A)
    For i = A To B + 1 Step -1
        Set mKids(i) = mKids(i - 1)
    Next
    Set mKids(B) = k
End Sub

Public Sub Swap(ByVal A As Long, ByVal B As Long)
    Dim k As MdiKid
    Set k = mKids(A)
    Set mKids(A) = mKids(B)
    Set mKids(B) = k
End Sub

Public Sub Remove(ByVal hWnd As LongLong)
    Dim i As Long, found As Boolean
    For i = 0 To mCount - 1
        If found Then Set mKids(i - 1) = mKids(i) Else found = (mKids(i).Window = hWnd)
    Next
    If found Then mCount = mCount - 1: Set mKids(mCount) = Nothing
End Sub
