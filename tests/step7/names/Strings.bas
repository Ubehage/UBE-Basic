Attribute VB_Name = "Strings"
' A module with the name of a module of the library.
Option Explicit
Public Total As Long

Public Function Twice(ByVal Text As String) As String
    Twice = Text & Text
End Function
