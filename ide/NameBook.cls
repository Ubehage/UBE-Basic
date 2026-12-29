VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NameBook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' How names are written: small letters give the spelling of the declaration. A later Add of a name replaces the earlier one.
Option Explicit

Private mKey() As String
Private mText() As String
Private mNext() As Long
Private mHead() As Long
Private mCount As Long
Private mUnder As NameBook      ' names that this book does not have are looked up there

Private Sub Class_Initialize()
    ReDim mKey(0 To 63): ReDim mText(0 To 63): ReDim mNext(0 To 63)
    ReDim mHead(0 To 4095)
End Sub

Public Property Set Under(ByVal Book As NameBook)
    Set mUnder = Book
End Property

Private Function Slot(ByVal Key As String) As Long
    Dim k As Long, h As Long
    For k = 1 To Len(Key)
        h = (h * 31 + (AscW(Mid$(Key, k, 1)) And &HFFFF&)) And &HFFFFF
    Next
    Slot = h And 4095
End Function

Private Function Find(ByVal Key As String) As Long
    Find = mHead(Slot(Key))
    Do While Find > 0
        If mKey(Find) = Key Then Exit Function
        Find = mNext(Find)
    Loop
End Function

Public Sub Add(ByVal Name As String)
    Dim key As String, k As Long, s As Long
    key = LCase$(Name)
    k = Find(key)
    If k > 0 Then mText(k) = Name: Exit Sub
    mCount = mCount + 1
    If mCount > UBound(mKey) Then ReDim Preserve mKey(0 To 2 * mCount): ReDim Preserve mText(0 To 2 * mCount): ReDim Preserve mNext(0 To 2 * mCount)
    s = Slot(key)
    mKey(mCount) = key
    mText(mCount) = Name
    mNext(mCount) = mHead(s)
    mHead(s) = mCount
End Sub

' The name as it was declared; a type character at its end stays.
Public Function Proper(ByVal Name As String) As String
    Dim k As Long, tail As String, stem As String
    stem = Name
    If Len(Name) > 1 Then If InStr("%&!#@$", Right$(Name, 1)) > 0 Then tail = Right$(Name, 1): stem = Left$(Name, Len(Name) - 1)
    k = Find(LCase$(stem))
    If k > 0 Then
        Proper = mText(k) & tail
    ElseIf mUnder Is Nothing Then
        Proper = Name
    Else
        Proper = mUnder.Proper(Name)
    End If
End Function

Public Property Get Count() As Long
    Count = mCount
End Property
