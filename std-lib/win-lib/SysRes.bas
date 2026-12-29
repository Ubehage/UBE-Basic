Attribute VB_Name = "SysRes"
' The resources of the program, and the language of the user (Windows).
Option Explicit

Private Declare Function GetUserDefaultUILanguage Lib "kernel32" () As Integer

' Where the tree of the program's resources is, or 0; the places of their bytes count from Base.
Public Function SysResources(ByRef Base As LongLong) As LongLong
    Dim place As Long
    Base = SysInstance()
    place = MemLong(Base + MemLong(Base + 60) + 152)          ' the third of the program's data directories
    If place <> 0 Then SysResources = Base + place
End Function

Public Function SysUiLanguage() As Long
    SysUiLanguage = GetUserDefaultUILanguage() And 65535
End Function
