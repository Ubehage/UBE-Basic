VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ClipOwner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The clipboard's selection, with what this program wrote there. Only SysClip's own thread uses it.
Option Explicit
Inherits XSelection

Private mCodes() As Long                          ' the formats, in the order they were written: 13, 8, 3 or 14, those with a name
Private mBlocks() As LongLong                     ' and their bytes, as Transfers.Packed makes them
Private mSizes() As LongLong
Private mCount As Long

Friend Property Get CodeCount() As Long
    CodeCount = mCount
End Property

Friend Function CodeAt(ByVal At As Long) As Long
    CodeAt = mCodes(At)
End Function

Friend Function BytesOf(ByVal Code As Long, ByRef N As LongLong) As LongLong
    Dim i As Long
    For i = 0 To mCount - 1
        If mCodes(i) = Code Then
            N = mSizes(i)
            BytesOf = MemAlloc(N + 2)
            MemCopy BytesOf, mBlocks(i), N
            Exit Function
        End If
    Next
End Function

Friend Sub Await(ByVal Milliseconds As Long)
    SysClip.Pump Milliseconds
End Sub

' Keeps the block at P. One of the same kind goes away: the two kinds of metafile, 3 and 14, stand for one another.
Friend Sub Add(ByVal Code As Long, ByVal P As LongLong, ByVal N As LongLong)
    Dim i As Long, k As Long
    For i = 0 To mCount - 1
        If mCodes(i) = Code Or mCodes(i) = 17 - Code Then
            MemFree mBlocks(i)
        Else
            mCodes(k) = mCodes(i): mBlocks(k) = mBlocks(i): mSizes(k) = mSizes(i)
            k = k + 1
        End If
    Next
    ReDim Preserve mCodes(0 To k): ReDim Preserve mBlocks(0 To k): ReDim Preserve mSizes(0 To k)
    mCodes(k) = Code: mBlocks(k) = P: mSizes(k) = N
    mCount = k + 1
End Sub

Friend Sub Clear()
    Dim i As Long
    For i = 0 To mCount - 1: MemFree mBlocks(i): Next
    mCount = 0
End Sub
