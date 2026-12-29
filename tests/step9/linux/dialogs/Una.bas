Attribute VB_Name = "Una"
Sub Main()
    Dim n As Integer, r As Long, s As String
    r = MsgBox("Yes or no", vbYesNo, "A title"): s = InputBox("Prompt", "T", "def")
    n = FreeFile: Open "una.txt" For Output As #n: Print #n, r; s: Close #n
End Sub
