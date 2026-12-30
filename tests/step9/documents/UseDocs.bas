Attribute VB_Name = "UseDocs"
Option Explicit

' OnlyDocs.dll (OnlyDocs.so) lies beside this program: an ActiveX DLL with only a UserDocument.
Public Sub Main()
    Dim o As Object, p As Object, f As Integer, t As Double
    f = FreeFile
    Open App.Path & "/UseDocs.txt" For Output As #f
    Set o = CreateObject("OnlyDocs.PlainDoc")
    Print #f, TypeName(o) & ": " & o.Words
    o.Display "from another program"
    Set p = CreateObject("OnlyDocs.PlainDoc")
    p.Times = 7
    Print #f, o.Words & ", " & o.Times & ", " & p.Times
    On Error Resume Next
    o.txtName.Text = "x"
    Print #f, "its controls: error " & Err.Number
    Err.Clear
    o.ScrollBars = 1
    Print #f, "UserDocument's own members: error " & Err.Number
    On Error GoTo 0
    t = Timer
    Do While Timer - t < 3: DoEvents: Loop
    o.Done
    Print #f, "done"
    Close #f
End Sub
