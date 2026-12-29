Attribute VB_Name = "DeclErrors"
Option Explicit
' Step 3.5: what the compiler refuses in a program's Declares for now. One error in each procedure:
' build it and compare with DeclErrors.txt.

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
