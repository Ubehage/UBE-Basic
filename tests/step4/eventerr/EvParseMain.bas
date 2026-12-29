Attribute VB_Name = "EvParseMain"
Option Explicit
' Events belong to classes (as VB6).

Public Event InModule()
Private WithEvents M As PSrc

Sub Main()
    RaiseEvent InModule
End Sub
