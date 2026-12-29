VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EditRows"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Where each row of a text box begins. The rows stand in one block with a gap at the last change; those behind it are
' kept as their distance from the end of the text. So a change of the text costs only the rows that it touches.
Option Explicit

Private mData As LongLong         ' a Long for each row
Private mRoom As LongLong
Private mCount As LongLong
Private mGap As LongLong
Private mLength As Long           ' of the text

Private Sub Class_Terminate()
    MemFree mData
End Sub

Friend Property Get Count() As Long
    Count = mCount
End Property

Friend Function StartOf(ByVal Row As LongLong) As Long
    If Row < mGap Then StartOf = MemLong(mData + Row * 4) Else StartOf = MemLong(mData + (Row + mRoom - mCount) * 4) + mLength
End Function

' The row that the character At is in.
Friend Function RowOf(ByVal At As Long) As Long
    Dim a As LongLong, b As LongLong, k As LongLong
    b = mCount - 1
    Do While a < b
        k = (a + b + 1) \ 2
        If StartOf(k) <= At Then a = k Else b = k - 1
    Loop
    RowOf = a
End Function

' The text has another length now; the rows from Row on keep their distance from its end.
Friend Sub SetLength(ByVal Row As LongLong, ByVal NewLength As Long)
    MoveGap Row
    mLength = NewLength
End Sub

' N rows from Row on give way to the Added ones at Source.
Friend Sub Change(ByVal Row As LongLong, ByVal N As LongLong, ByVal Source As LongLong, ByVal Added As LongLong)
    Dim fresh As LongLong, room As LongLong, behind As LongLong
    MoveGap Row
    If mCount - N + Added > mRoom Then
        room = (mCount - N + Added) * 3 \ 2 + 16
        fresh = MemAlloc(room * 4)
        behind = mCount - Row - N
        If Row > 0 Then MemCopy fresh, mData, Row * 4
        If behind > 0 Then MemCopy fresh + (room - behind) * 4, mData + (mRoom - behind) * 4, behind * 4
        MemFree mData
        mData = fresh: mRoom = room
    End If
    If Added > 0 Then MemCopy mData + Row * 4, Source, Added * 4
    mCount = mCount - N + Added
    mGap = Row + Added
End Sub

Private Sub MoveGap(ByVal Row As LongLong)
    Dim wide As LongLong, p As LongLong
    wide = (mRoom - mCount) * 4
    Do While mGap > Row
        mGap = mGap - 1
        p = mData + mGap * 4
        MemLong(p + wide) = MemLong(p) - mLength
    Loop
    Do While mGap < Row
        p = mData + mGap * 4
        MemLong(p) = MemLong(p + wide) + mLength
        mGap = mGap + 1
    Loop
End Sub
