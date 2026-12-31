Attribute VB_Name = "DeclErrors"
Option Explicit
' Step 3.5: a program's Declares with Strings, which the compiler refused at first. DeclClass.ube uses this module; built by itself it has no error.

Private Declare Function TakesText Lib "kernel32" Alias "lstrlenW" (ByVal Text As String) As Long
Private Declare Function GivesText Lib "kernel32" Alias "GetCommandLineW" () As String

Sub Main()
End Sub

Sub TextParameter()
    Dim n As Long
    n = TakesText("abc")
End Sub

Sub TextResult()
    Dim s As String
    s = GivesText()
End Sub
