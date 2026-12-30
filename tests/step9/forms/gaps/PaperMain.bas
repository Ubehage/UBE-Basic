Attribute VB_Name = "PaperMain"
' Palette of a UserDocument and of a property page, and what else can be set of a document. (VB6 cannot compile a program with a document in it.)
Option Explicit

Sub Main()
    LogName = "Paper.txt"
    If Dir$(App.Path & "/" & LogName) <> "" Then Kill App.Path & "/" & LogName
    Sheet.Show
    Sheet.Parent.Width = 6000: Sheet.Parent.Height = 4500
    Sheet.Look
    Settle 1
    Unload Sheet.Parent
    FBlot.Show
    FBlot.Blot1.ShowPropertyPages
    Say Good & " good, " & Wrong & " wrong"
    Unload FBlot
End Sub
