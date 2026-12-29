VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EditText"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The characters of a text box. They stand in one block with a gap at the place of the last change, so that a change there moves nothing,
' however long the text is.
Option Explicit

Private mData As LongLong
Private mRoom As LongLong         ' characters that the block can hold
Private mCount As LongLong
Private mGap As LongLong          ' the gap is before this character
Private mSpare As LongLong        ' for Slice: a copy of what the gap parts
Private mSpareRoom As LongLong

Private Sub Class_Terminate()
    MemFree mData
    MemFree mSpare
End Sub

Friend Property Get Count() As Long
    Count = mCount
End Property

' 0 outside the text.
Friend Function CodeAt(ByVal At As LongLong) As Long
    If At < 0 Or At >= mCount Then Exit Function
    If At >= mGap Then At = At + mRoom - mCount
    CodeAt = MemInteger(mData + At * 2) And 65535
End Function

' N characters from At on give way to the Added ones at Source.
Friend Sub Change(ByVal At As LongLong, ByVal N As LongLong, ByVal Source As LongLong, ByVal Added As LongLong)
    Dim fresh As LongLong, room As LongLong, behind As LongLong
    MoveGap At
    If mCount - N + Added > mRoom Then
        room = (mCount - N + Added) * 3 \ 2 + 32
        fresh = MemAlloc(room * 2)
        behind = mCount - At - N
        If At > 0 Then MemCopy fresh, mData, At * 2
        If behind > 0 Then MemCopy fresh + (room - behind) * 2, mData + (mRoom - behind) * 2, behind * 2
        MemFree mData
        mData = fresh: mRoom = room
    End If
    If Added > 0 Then MemCopy mData + At * 2, Source, Added * 2
    mCount = mCount - N + Added
    mGap = At + Added
End Sub

Private Sub MoveGap(ByVal At As LongLong)
    Dim wide As LongLong
    wide = mRoom - mCount
    If At < mGap Then
        MemCopy mData + (At + wide) * 2, mData + At * 2, (mGap - At) * 2
    ElseIf At > mGap Then
        MemCopy mData + mGap * 2, mData + (mGap + wide) * 2, (At - mGap) * 2
    End If
    mGap = At
End Sub

Friend Sub CopyTo(ByVal At As LongLong, ByVal N As LongLong, ByVal Target As LongLong)
    Dim k As LongLong
    If At < mGap Then
        k = mGap - At
        If k > N Then k = N
        MemCopy Target, mData + At * 2, k * 2
    End If
    If N > k Then MemCopy Target + k * 2, mData + (At + k + mRoom - mCount) * 2, (N - k) * 2
End Sub

' The address of N characters from At on. It holds until the next change or Slice.
Friend Function Slice(ByVal At As LongLong, ByVal N As LongLong) As LongLong
    If At + N <= mGap Then Slice = mData + At * 2: Exit Function
    If At >= mGap Then Slice = mData + (At + mRoom - mCount) * 2: Exit Function
    If N > mSpareRoom Then
        MemFree mSpare
        mSpareRoom = 0: mSpare = 0
        mSpare = MemAlloc(N * 4)
        mSpareRoom = N * 2
    End If
    CopyTo At, N, mSpare
    Slice = mSpare
End Function

Friend Function Part(ByVal At As LongLong, ByVal N As LongLong) As String
    Dim s As LongLong
    If N <= 0 Then Exit Function
    s = StrAlloc(N * 2)
    CopyTo At, N, s
    MemInteger(s + N * 2) = 0
    Part = StrTake(s)
End Function

' Where the next line feed stands from At on, or the end.
Friend Function LineFeed(ByVal At As LongLong) As LongLong
    Dim p As LongLong, last As LongLong
    If At < mGap Then
        p = mData + At * 2: last = mData + mGap * 2
        Do While p < last
            If MemInteger(p) = 10 Then LineFeed = (p - mData) \ 2: Exit Function
            p = p + 2
        Loop
        At = mGap
    End If
    p = mData + (At + mRoom - mCount) * 2: last = mData + mRoom * 2
    Do While p < last
        If MemInteger(p) = 10 Then LineFeed = (p - mData) \ 2 - (mRoom - mCount): Exit Function
        p = p + 2
    Loop
    LineFeed = mCount
End Function
