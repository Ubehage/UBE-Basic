Attribute VB_Name = "InParts"
Option Explicit

' Pages.dll or Pages.exe lies beside this program: its class PageTest does what Pages.vbp does.
Public Sub Main()
    Dim o As Object, f As Integer, s As String
    Set o = CreateObject("Pages.PageTest")
    s = o.Run("InParts.txt")
    f = FreeFile
    Open App.Path & "/InParts.end" For Output As #f
    Print #f, s
    Close #f
End Sub
