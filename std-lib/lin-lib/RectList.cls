VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RectList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An area made of rectangles that do not overlap: what of a window can be seen, or has to be painted.
Option Explicit

Private mR() As Long              ' left, top, right, bottom of each
Private mCount As Long

Private Sub Class_Initialize()
    ReDim mR(0 To 31)
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

' The address of the rectangles.
Public Function Place() As LongLong
    Place = VarPtr(mR(0))
End Function

Public Sub Clear()
    mCount = 0
End Sub

Public Sub Item(ByVal i As Long, R() As Long)
    Dim k As Long
    For k = 0 To 3: R(k) = mR(i * 4 + k): Next
End Sub

' (for one that overlaps nothing that is there)
Public Sub Append(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim k As Long
    If X1 >= X2 Or Y1 >= Y2 Then Exit Sub
    k = mCount * 4
    If k > UBound(mR) Then ReDim Preserve mR(0 To k * 2 - 1)
    mR(k) = X1: mR(k + 1) = Y1: mR(k + 2) = X2: mR(k + 3) = Y2
    mCount = mCount + 1
End Sub

Public Sub Add(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    If X1 >= X2 Or Y1 >= Y2 Then Exit Sub
    Remove X1, Y1, X2, Y2
    Append X1, Y1, X2, Y2
End Sub

Public Sub Remove(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim i As Long, n As Long, k As Long, a As Long, b As Long, c As Long, d As Long
    n = mCount
    Do While i < n
        k = i * 4
        a = mR(k): b = mR(k + 1): c = mR(k + 2): d = mR(k + 3)
        If a < X2 And c > X1 And b < Y2 And d > Y1 Then
            ' it goes, and what is left above, below, left and right comes at the end
            mCount = mCount - 1: n = n - 1
            If n <> i Then CopyRect n, i
            If mCount <> n Then CopyRect mCount, n
            Append a, b, c, Y1
            Append a, Y2, c, d
            Append a, IIf(b > Y1, b, Y1), X1, IIf(d < Y2, d, Y2)
            Append X2, IIf(b > Y1, b, Y1), c, IIf(d < Y2, d, Y2)
        Else
            i = i + 1
        End If
    Loop
End Sub

Private Sub CopyRect(ByVal From As Long, ByVal Into As Long)
    Dim k As Long
    For k = 0 To 3: mR(Into * 4 + k) = mR(From * 4 + k): Next
End Sub

' Only what is inside stays.
Public Sub Keep(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim i As Long, n As Long, k As Long
    For i = 0 To mCount - 1
        k = i * 4
        If mR(k) < X1 Then mR(k) = X1
        If mR(k + 1) < Y1 Then mR(k + 1) = Y1
        If mR(k + 2) > X2 Then mR(k + 2) = X2
        If mR(k + 3) > Y2 Then mR(k + 3) = Y2
        If mR(k) < mR(k + 2) And mR(k + 1) < mR(k + 3) Then
            If n <> i Then CopyRect i, n
            n = n + 1
        End If
    Next
    mCount = n
End Sub

Public Function Has(ByVal X As Long, ByVal Y As Long) As Boolean
    Dim k As Long
    For k = 0 To mCount * 4 - 1 Step 4
        If X >= mR(k) Then If Y >= mR(k + 1) Then If X < mR(k + 2) Then If Y < mR(k + 3) Then Has = True: Exit Function
    Next
End Function

Public Sub KeepList(ByVal Other As RectList)
    Dim was As RectList, a(0 To 3) As Long, b(0 To 3) As Long, i As Long, j As Long
    Set was = New RectList
    was.CopyOf Me
    mCount = 0
    For i = 0 To was.Count - 1
        was.Item i, a
        For j = 0 To Other.Count - 1
            Other.Item j, b
            Append IIf(a(0) > b(0), a(0), b(0)), IIf(a(1) > b(1), a(1), b(1)), IIf(a(2) < b(2), a(2), b(2)), IIf(a(3) < b(3), a(3), b(3))
        Next
    Next
End Sub

Public Sub AddList(ByVal Other As RectList)
    Dim i As Long, r(0 To 3) As Long
    For i = 0 To Other.Count - 1
        Other.Item i, r
        Add r(0), r(1), r(2), r(3)
    Next
End Sub

Public Sub RemoveList(ByVal Other As RectList)
    Dim i As Long, r(0 To 3) As Long
    For i = 0 To Other.Count - 1
        Other.Item i, r
        Remove r(0), r(1), r(2), r(3)
    Next
End Sub

Public Sub CopyOf(ByVal Other As RectList)
    mCount = Other.Count
    If mCount * 4 > UBound(mR) Then ReDim mR(0 To mCount * 8 - 1)
    MemCopy VarPtr(mR(0)), Other.Place(), mCount * 16&
End Sub

Public Sub Shift(ByVal Dx As Long, ByVal Dy As Long)
    Dim k As Long
    For k = 0 To mCount * 4 - 1 Step 2
        mR(k) = mR(k) + Dx: mR(k + 1) = mR(k + 1) + Dy
    Next
End Sub

' The rectangle around all of it; all 0 for nothing.
Public Sub Bounds(R() As Long)
    Dim i As Long, k As Long
    For k = 0 To 3: R(k) = 0: Next
    If mCount = 0 Then Exit Sub
    For k = 0 To 3: R(k) = mR(k): Next
    For i = 1 To mCount - 1
        k = i * 4
        If mR(k) < R(0) Then R(0) = mR(k)
        If mR(k + 1) < R(1) Then R(1) = mR(k + 1)
        If mR(k + 2) > R(2) Then R(2) = mR(k + 2)
        If mR(k + 3) > R(3) Then R(3) = mR(k + 3)
    Next
End Sub
