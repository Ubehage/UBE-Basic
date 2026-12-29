VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ListItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The items of a list box: records of ROW bytes in blocks of up to BLOCK of them, so that a new one between a million others moves only
' its neighbors. A record: +0 the text (a String's address), +8 the item's data, +16 Long 1 when it is chosen, +20 Long its height.
Option Explicit

Private Const ROW As Long = 24
Private Const BLOCK As Long = 512
Private Const HALF As Long = 256

Private mAt() As LongLong         ' the blocks
Private mHeld() As Long           ' how many records are in each
Private mFirst() As Long          ' the number of its first one: known for the first mKnown blocks
Private mKnown As Long
Private mBlocks As Long
Private mCount As Long
Private mLast As Long             ' the block that was asked for last

Private Sub Class_Initialize()
    ReDim mAt(0 To 15): ReDim mHeld(0 To 15): ReDim mFirst(0 To 15)
End Sub

Private Sub Class_Terminate()
    Clear
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

' The record of an item. It stays there until an item comes or goes.
Public Function Item(ByVal Index As Long) As LongLong
    Dim k As Long
    k = mLast
    If k < mKnown Then
        k = Index - mFirst(k)
        If k >= 0 Then If k < mHeld(mLast) Then Item = mAt(mLast) + k * ROW: Exit Function
    End If
    mLast = BlockOf(Index)
    Item = mAt(mLast) + (Index - mFirst(mLast)) * ROW
End Function

Private Function BlockOf(ByVal Index As Long) As Long
    Dim lo As Long, hi As Long, k As Long
    Do While mKnown < mBlocks
        If mKnown > 0 Then
            k = mFirst(mKnown - 1) + mHeld(mKnown - 1)
            If k > Index Then Exit Do
            mFirst(mKnown) = k
        Else
            mFirst(0) = 0
        End If
        mKnown = mKnown + 1
    Loop
    hi = mKnown - 1
    Do While lo < hi
        k = (lo + hi + 1) \ 2
        If mFirst(k) <= Index Then lo = k Else hi = k - 1
    Loop
    BlockOf = lo
End Function

' Room for a new item, filled with zeros: its record, or 0 when memory runs out.
Public Function Insert(ByVal Index As Long) As LongLong
    Dim k As Long, i As Long, p As LongLong
    If mBlocks = 0 Then
        If Not NewBlock(0) Then Exit Function
    ElseIf Index = mCount Then
        k = mBlocks - 1
        If mHeld(k) = BLOCK Then
            k = k + 1
            If Not NewBlock(k) Then Exit Function
        End If
        i = mHeld(k)
    Else
        k = BlockOf(Index)
        i = Index - mFirst(k)
        If mHeld(k) = BLOCK Then
            If Not NewBlock(k + 1) Then Exit Function
            MemCopy mAt(k + 1), mAt(k) + HALF * ROW, HALF * ROW
            mHeld(k) = HALF: mHeld(k + 1) = HALF
            If i > HALF Then k = k + 1: i = i - HALF
        End If
    End If
    p = mAt(k) + i * ROW
    If i < mHeld(k) Then MemCopy p + ROW, p, (mHeld(k) - i) * ROW
    MemZero p, ROW
    mHeld(k) = mHeld(k) + 1
    mCount = mCount + 1
    If mKnown > k + 1 Then mKnown = k + 1
    Insert = p
End Function

Private Function NewBlock(ByVal At As Long) As Boolean
    Dim p As LongLong, k As Long
    p = SysAlloc(BLOCK * ROW)
    If p = 0 Then Exit Function
    If mBlocks > UBound(mAt) Then
        k = mBlocks * 2
        ReDim Preserve mAt(0 To k): ReDim Preserve mHeld(0 To k): ReDim Preserve mFirst(0 To k)
    End If
    k = mBlocks - At
    If k > 0 Then
        MemCopy VarPtr(mAt(At + 1)), VarPtr(mAt(At)), k * 8
        MemCopy VarPtr(mHeld(At + 1)), VarPtr(mHeld(At)), k * 4
    End If
    mAt(At) = p: mHeld(At) = 0
    mBlocks = mBlocks + 1
    If mKnown > At Then mKnown = At
    NewBlock = True
End Function

Public Sub Remove(ByVal Index As Long)
    Dim k As Long, i As Long, p As LongLong
    k = BlockOf(Index)
    i = Index - mFirst(k)
    p = mAt(k) + i * ROW
    StrFree MemLongLong(p)
    mHeld(k) = mHeld(k) - 1
    mCount = mCount - 1
    If i < mHeld(k) Then MemCopy p, p + ROW, (mHeld(k) - i) * ROW
    If mHeld(k) = 0 Then
        DropBlock k
    ElseIf k + 1 < mBlocks Then
        If mHeld(k) + mHeld(k + 1) <= HALF Then
            MemCopy mAt(k) + mHeld(k) * ROW, mAt(k + 1), mHeld(k + 1) * ROW
            mHeld(k) = mHeld(k) + mHeld(k + 1)
            DropBlock k + 1
        End If
    End If
    If mKnown > k + 1 Then mKnown = k + 1
    If mKnown > mBlocks Then mKnown = mBlocks
End Sub

Private Sub DropBlock(ByVal At As Long)
    Dim n As Long
    MemFree mAt(At)
    mBlocks = mBlocks - 1
    n = mBlocks - At
    If n > 0 Then
        MemCopy VarPtr(mAt(At)), VarPtr(mAt(At + 1)), n * 8
        MemCopy VarPtr(mHeld(At)), VarPtr(mHeld(At + 1)), n * 4
    End If
    If mKnown > At Then mKnown = At
End Sub

Public Sub Clear()
    Dim k As Long, i As Long
    For k = 0 To mBlocks - 1
        For i = 0 To mHeld(k) - 1
            StrFree MemLongLong(mAt(k) + i * ROW)
        Next
        MemFree mAt(k)
    Next
    mBlocks = 0: mCount = 0: mKnown = 0: mLast = 0
End Sub
