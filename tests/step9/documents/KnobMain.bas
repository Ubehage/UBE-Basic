Attribute VB_Name = "KnobMain"
' An ActiveX control (../ocx) and a picture (.dox) on a document. "Knobs print" prints it too.
Option Explicit

Private Sub Gone(ByVal File As String)
    If Dir$(App.Path & "/" & File) <> "" Then Kill App.Path & "/" & File
End Sub

Sub Main()
    Gone "Knobs.txt": Gone "KnobDoc.vbd"
    KnobDoc.Show
    Set Window = KnobDoc.Parent
    InFront
    Settle 1
    Check "first", KnobDoc.Look, "0 8.25 True KnobDoc"
    Click 48, 128
    Check "a click into its text", KnobDoc.Focus, "Knob1"
    Keys "{TAB}{TAB}"
    Check "Tab leaves it", KnobDoc.Focus, "Text1"
    Order "no click", ""
    Click 60, 70
    Order "a click on it", "Knob click"
    KnobDoc.SetViewport 0, 900
    Settle 0.3
    Click 60, 10
    Order "and when it is scrolled", "Knob click"
    KnobDoc.Turn 60
    Settle 1.5
    If Trim$(Command$) = "print" Then KnobDoc.PrintIt: Settle 4: Say "printed on " & Printer.DeviceName
    Unload Window
    Settle 0.3
    KnobDoc.Show
    Settle 1.5
    Check "saved: a number and a font", KnobDoc.Look, "60 13.5 True KnobDoc"
    Unload KnobDoc.Parent
    Finish
End Sub
