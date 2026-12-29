Attribute VB_Name = "FontNames"
' The names of the fonts for the screen or a printer: the families fontconfig knows, sorted.
Option Explicit

Public Function FontsOf(ByVal Dc As LongPtr, List() As String) As Long
    SysLockEnter FontLock
    FontsOf = FamilyNames(List)
    SysLockLeave FontLock
End Function
