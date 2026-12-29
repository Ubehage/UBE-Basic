Attribute VB_Name = "SysRes"
' The resources of the program, and the language of the user (Linux).
Option Explicit

Private Tongue As Long            ' SysUiLanguage; every thread works out the same

' Where the tree of the program's resources is; the places of their bytes count from Base.
Public Function SysResources(ByRef Base As LongLong) As LongLong
    Base = ProjectResources
    SysResources = Base
End Function

' By LC_ALL, LC_MESSAGES or LANG, as the number Windows has for the language.
Public Function SysUiLanguage() As Long
    If Tongue = 0 Then Tongue = SysMessageLcid()
    SysUiLanguage = Tongue
End Function
