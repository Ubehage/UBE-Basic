Attribute VB_Name = "Strings"
' What a copy cannot change (Refused.ube): each line has a message of its own (Refused.txt).
Option Explicit
Option Compare Text

Private Const MAXLL As LongLong = 5

' another heading than the library's
Public Function Mid(Text As String, ByVal Start As LongLong) As String
    Mid = Text
End Function

' made by the compiler itself
Public Function Len(Expression As String) As LongLong
    Len = 1
End Function

' the library had it when the copy was made
Private Function Gone() As Long
Attribute Gone.UBE_CopyOf = "0123456789abcdef"
End Function

' new, with the name of a parameter of a changed procedure
Private Function Number() As Long
End Function

Public Function Space(ByVal Number As LongLong) As String
    Space = "x"
End Function
