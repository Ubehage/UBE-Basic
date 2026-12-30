Attribute VB_Name = "Shown"
' Adds what it was started with to Shown.txt beside it. VB6 compiles the same source.
Option Explicit

Sub Main()
    Dim v As Variant
    v = Command
    Open App.Path & "/Shown.txt" For Append As #1
    Print #1, "[" & Command$ & "]" & IIf(v = Command$, "", " Command: [" & v & "]") & " " & TypeName(v)
    Close #1
End Sub
