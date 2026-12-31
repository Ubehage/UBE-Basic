Attribute VB_Name = "MElse"
Option Explicit

Public Function MOther() As Collection
    Set MOther = New Collection
End Function

Function Elsewhere() As String
    ' here the modules are meant, and this module's own function MOther
    Elsewhere = MVar.Count & MVar.Tell() & MFn.Tell() & MEnum.Tell() & ", own function " & MOther.Count
End Function
