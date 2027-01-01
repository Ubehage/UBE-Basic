VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LinePlaces"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Which line of the file was which line of the text, at the moment when a compiler or a check began to read it (TextBuffer.Places).
Option Explicit

Private mAt() As Long              ' of each line its place in the file, from 1, and its number (TextBuffer.LineId)
Private mId() As Long
Private mCount As Long

Public Sub Take(ByRef At() As Long, ByRef Id() As Long, ByVal Count As Long)
    mAt = At: mId = Id
    mCount = Count
End Sub

' The number of the line that InFile was; a hidden line counts as the one that it hangs on. 0: it was before the first one.
Public Function IdAt(ByVal InFile As Long) As Long
    Dim low As Long, high As Long, k As Long
    If mCount = 0 Then Exit Function
    If InFile < mAt(0) Then Exit Function
    high = mCount - 1
    Do While low < high
        k = (low + high + 1) \ 2
        If mAt(k) <= InFile Then low = k Else high = k - 1
    Loop
    IdAt = mId(low)
End Function
