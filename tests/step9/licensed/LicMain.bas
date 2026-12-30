Attribute VB_Name = "LicMain"
Option Explicit

Private Sub Say(ByVal Text As String)
    Dim f As Integer
    f = FreeFile
    Open App.Path & "/Lic.txt" For Append As #f
    Print #f, Text
    Close #f
End Sub

' A control on a form, one made with Controls.Add, and the Licenses collection for one of the project (README.md).
Public Sub Main()
    Dim c As Object, t As Double, s As String
    On Error GoTo Bad
    s = "the form: "
    LicForm.Show
    Say s & LicForm.Stamp1.Word
    s = "Controls.Add: "
    Set c = LicForm.Controls.Add("UbeLic.Stamp", "Second")
    c.Move 2700, 150
    c.Visible = True
    Say s & c.Word
    s = "Licenses.Add: "
    Say s & Licenses.Add("UbeLic.Stamp")
    t = Timer
    Do While Timer < t + 3
        DoEvents
    Loop
    Unload LicForm
    Exit Sub
Bad:
    Say s & Err.Number & " " & Err.Description
    Resume Next
End Sub
