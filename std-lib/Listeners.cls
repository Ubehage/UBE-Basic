VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Listeners"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Interfaces of others that want to be told something (Givers.bas): each is held until it is taken away.
Option Explicit

Private mAt() As LongLong
Private mNumber() As Long
Private mCount As Long
Private mLast As Long

Private Sub Class_Terminate()
    Dim i As Long
    For i = 0 To mCount - 1
        ObjRelease mAt(i)
    Next
End Sub

' The number to take it away with.
Friend Function Add(ByVal P As LongLong) As Long
    If mCount = 0 Then
        ReDim mAt(0 To 3): ReDim mNumber(0 To 3)
    ElseIf mCount > UBound(mAt) Then
        ReDim Preserve mAt(0 To 2 * mCount): ReDim Preserve mNumber(0 To 2 * mCount)
    End If
    ObjAddRef P
    mLast = mLast + 1
    mAt(mCount) = P
    mNumber(mCount) = mLast
    mCount = mCount + 1
    Add = mLast
End Function

' By its number, or (Number 0) the one at P. False: there is none such.
Friend Function Drop(ByVal Number As Long, ByVal P As LongLong) As Boolean
    Dim i As Long, k As Long, gone As LongLong
    For i = 0 To mCount - 1
        If IIf(Number = 0, mAt(i) = P, mNumber(i) = Number) Then Exit For
    Next
    If i = mCount Then Exit Function
    gone = mAt(i)
    For k = i To mCount - 2
        mAt(k) = mAt(k + 1): mNumber(k) = mNumber(k + 1)
    Next
    mCount = mCount - 1
    ObjRelease gone
    Drop = True
End Function

' How many there are, and they themselves, each counted. (What they are told may add or take away some.)
Friend Function All(ByRef Them() As LongLong) As Long
    Dim i As Long
    If mCount = 0 Then Exit Function
    Them = mAt
    For i = 0 To mCount - 1
        ObjAddRef Them(i)
    Next
    All = mCount
End Function
