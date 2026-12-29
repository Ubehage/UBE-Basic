Attribute VB_Name = "OnGoToParse"
Option Explicit
' On ... GoTo and On ... GoSub parse errors: one per procedure.

Sub Main()
    On 1 Resume Here
Here:
End Sub

Sub NoLabel()
    On 1 GoTo Here,
Here:
End Sub
