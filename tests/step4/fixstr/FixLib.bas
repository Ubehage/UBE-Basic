Attribute VB_Name = "FixLib"
Option Explicit
' A module's String * n, reached as FixLib.Code from another module.

Public Code As String * 3

Public Function Tag() As String
    Tag = "[" & Code & "]"
End Function
