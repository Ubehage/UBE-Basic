Attribute VB_Name = "DebugScript"
' Drives the debugger from a script, without an IDE: DebugScript script-file [name=value ...]
' The commands are in ScriptRun.cls.
Option Explicit

Sub Main()
    Dim run As ScriptRun
    Console.Show
    Set run = New ScriptRun
    run.Play Command$
End Sub
