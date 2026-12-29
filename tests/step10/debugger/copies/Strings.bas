Attribute VB_Name = "Strings"
Option Explicit

Private Marks As Long

Public Function Left(Text As String, ByVal Length As LongLong) As String
Attribute Left.UBE_ArgNames = "String Length"
    Dim n As LongLong
    n = Length
    If n > Len(Text) Then n = Len(Text)
    Left = Marked(Mid$(Text, 1, n))
End Function

Private Function Marked(ByVal Text As String) As String
    Marks = Marks + 1
    Marked = "<" & Text & ">"
End Function
