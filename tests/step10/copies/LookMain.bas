Attribute VB_Name = "LookMain"
' Members of forms and controls with copies. Writes Looks.txt.
Option Explicit

Public Sub Report(ByVal Text As String)
    Dim f As Integer
    f = FreeFile: Open App.Path & "/Looks.txt" For Append As #f
    Print #f, Text
    Close #f
End Sub

Sub Main()
    If Dir$(App.Path & "/Looks.txt") <> "" Then Kill App.Path & "/Looks.txt"
    Form1.Show
End Sub
