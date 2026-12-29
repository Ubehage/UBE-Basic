Attribute VB_Name = "InPapers"
Option Explicit

' Papers.dll or Papers.exe lies beside this program: its class DocTest opens documents that are in it.
Public Sub Main()
    Dim o As Object, f As Integer, s As String
    Set o = CreateObject("Papers.DocTest")
    s = o.Run
    f = FreeFile
    Open App.Path & "/InPapers.txt" For Output As #f
    Print #f, s
    Close #f
End Sub
