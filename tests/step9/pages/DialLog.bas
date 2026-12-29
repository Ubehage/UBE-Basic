Attribute VB_Name = "DialLog"
Option Explicit
Private mNotes As String

Public Sub Note(ByVal Text As String)
    mNotes = mNotes & IIf(mNotes = "", "", " ") & Text
End Sub

' What was noted since the last time.
Public Function TakeNotes() As String
    TakeNotes = mNotes
    mNotes = ""
End Function
