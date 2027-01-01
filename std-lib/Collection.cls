VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Collection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's Collection (vb6-lang/14-interaction-info-errors.md "Collection"). How it keeps its items: Collections.bas.
Option Explicit

Private mRec As LongLong              ' 0: it stands for the Collection of another program
Private mFar As LongLong              ' (CollStand.bas), which this is

Private Sub Class_Initialize()
    mRec = CollNew()
End Sub

' Item goes at the end, or before or after an item named by its number or key.
Public Sub Add(Item As Variant, Optional Key As Variant, Optional Before As Variant, Optional After As Variant)
    If mRec = 0 Then CollFarCall 0, mFar, VarPtr(Item), VarPtr(Key), VarPtr(Before), VarPtr(After): Exit Sub
    CollAdd mRec, VarPtr(Item), VarPtr(Key), VarPtr(Before), VarPtr(After)
End Sub

' The item with the number (from 1) or the key Index.
Public Function Item(Index As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    If mRec = 0 Then CollFarCall 1, mFar, VarPtr(Index), VarPtr(Item), 0, 0: Exit Function
    CollItem mRec, VarPtr(Index), VarPtr(Item)
End Function

Public Function Count() As LongLong
    If mRec = 0 Then CollFarCall 2, mFar, VarPtr(Count), 0, 0, 0: Exit Function
    Count = CollCount(mRec)
End Function

Public Sub Remove(Index As Variant)
    If mRec = 0 Then CollFarCall 3, mFar, VarPtr(Index), 0, 0, 0: Exit Sub
    CollRemove mRec, VarPtr(Index)
End Sub

' What For Each uses.
Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Dim c As Collection
    If mRec = 0 Then CollFarCall 4, mFar, VarPtr([_NewEnum]), 0, 0, 0: Exit Function
    Set c = Me
    Set [_NewEnum] = EachStart(c)
End Function

' For Each: a place in the list of running loops, and leaving it.
Friend Function EnterEach() As LongLong
    EnterEach = EachEnter(mRec)
End Function

Friend Sub LeaveEach(ByVal E As LongLong)
    EachLeave mRec, E
End Sub

' For the library's own lists, which have no keys (so that a program without keyed Collections has nothing that sorts texts): Item goes
' at the end, or before the item with the number Before; the item with the number I; it goes out.
Friend Sub Put(Item As Variant, Optional ByVal Before As LongLong)
    CollPut mRec, VarPtr(Item), Before
End Sub

Friend Function At(ByVal I As LongLong) As Variant
    CollAt mRec, I, VarPtr(At)
End Function

Friend Sub TakeOut(ByVal I As LongLong)
    CollTakeOut mRec, I
End Sub

' From now on it stands for the Collection Far of another program.
Friend Sub StandFor(ByVal Far As LongLong)
    CollFree mRec
    mRec = 0
    ObjAddRef Far
    mFar = Far
    CollFarAt = VarPtr(mFar) - ObjPtr(Me)
End Sub

Private Sub Class_Terminate()
    If mFar <> 0 Then ObjRelease mFar: mFar = 0
    If mRec <> 0 Then CollFree mRec     ' 0: no memory for the record
    ' (at the end of the program an older object may still look into it)
    mRec = CollNone()
End Sub
