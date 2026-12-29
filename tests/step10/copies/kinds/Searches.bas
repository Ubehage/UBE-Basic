Attribute VB_Name = "Searches"
Option Explicit

' the operator Like of the program's own code: without regard to case
Public Function StrLike(ByVal S As LongLong, ByVal Pattern As LongLong) As Boolean
    StrLike = Alike(SearchTable(1, False), S, Pattern)
End Function
