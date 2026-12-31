VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LineTrail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Places in one text that go with their lines when the text is changed, for as long as somebody wants them (MistakeBook).
Option Explicit

Private WithEvents mBuffer As TextBuffer
Private mLine() As Long            ' -1: this number is free
Private mSource() As String        ' what stood in the line at first: it says which of several changed lines is meant
Private mCount As Long
Private mUsed As Long
Private mMoved As Boolean

Private Sub Class_Initialize()
    ReDim mLine(0 To 15): ReDim mSource(0 To 15)
End Sub

Public Property Get Buffer() As TextBuffer
    Set Buffer = mBuffer
End Property

Public Property Set Buffer(ByVal NewBuffer As TextBuffer)
    Set mBuffer = NewBuffer
End Property

' Gives the number of the place.
Public Function Add(ByVal Line As Long) As Long
    Dim k As Long
    If Line < 0 Then Line = 0
    If Line >= mBuffer.Count Then Line = mBuffer.Count - 1
    k = mCount
    If mUsed < mCount Then
        For k = 0 To mCount - 1
            If mLine(k) < 0 Then Exit For
        Next
    End If
    If k > UBound(mLine) Then ReDim Preserve mLine(0 To 2 * k): ReDim Preserve mSource(0 To 2 * k)
    mLine(k) = Line: mSource(k) = Trim$(mBuffer.Item(Line))
    If k = mCount Then mCount = mCount + 1
    mUsed = mUsed + 1
    Add = k
End Function

Public Sub Drop(ByVal Number As Long)
    mLine(Number) = -1: mSource(Number) = ""
    mUsed = mUsed - 1
End Sub

Public Property Get Used() As Long
    Used = mUsed
End Property

Public Property Get LineNow(ByVal Number As Long) As Long
    LineNow = mLine(Number)
End Property

' True once after a place has got another line.
Public Function HasMoved() As Boolean
    HasMoved = mMoved
    mMoved = False
End Function

Private Sub mBuffer_Changed(ByVal First As Long, ByVal Removed As Long, ByVal Added As Long)
    Dim k As Long, l As Long, n As Long, at As Long
    ' (another text altogether, read from the file: the lines stay where they are)
    If First = 0 And Added = mBuffer.Count And Removed = 1 And Added > 1 Then
        For k = 0 To mCount - 1
            If mLine(k) > 0 Then GoTo Whole
        Next
    End If
    For k = 0 To mCount - 1
        l = mLine(k)
        If l >= First + Removed Then
            If Added <> Removed Then l = l + Added - Removed
        ElseIf l >= First Then
            If l >= First + Added Then l = First + Added - 1
            If Added > 1 Or Removed > 1 Then
                For n = 0 To Added - 1
                    ' (the nearest one, looking up and down from there)
                    at = l + (n \ 2 + 1) * IIf(n Mod 2 = 0, 1, -1)
                    If n = 0 Then If Trim$(mBuffer.Item(l)) = mSource(k) Then Exit For
                    If at >= First And at < First + Added Then If Trim$(mBuffer.Item(at)) = mSource(k) Then l = at: Exit For
                Next
            End If
        End If
        If l <> mLine(k) Then mLine(k) = l: mMoved = True
    Next
    Exit Sub
Whole:
    For k = 0 To mCount - 1
        If mLine(k) >= mBuffer.Count Then mLine(k) = mBuffer.Count - 1
    Next
    mMoved = True
End Sub
