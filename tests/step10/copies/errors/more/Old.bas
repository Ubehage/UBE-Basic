Attribute VB_Name = "Strings"
Option Explicit

' the library's is another since this copy was made: the program is made with the copy, and a warning
Public Function Space(ByVal Number As LongLong) As String
Attribute Space.UBE_CopyOf = "0000000000000000"
    Space = String(Number, "_")
End Function
