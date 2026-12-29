Attribute VB_Name = "Compose1"
' Typing with an input method, by hand or by VBoxManage; Escape ends it. The characters are written as their codes.
Option Explicit

Sub Main()
    Console.Show
    FCompose.Show
End Sub

Public Function Codes(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        Codes = Codes & IIf(i > 1, " ", "") & Hex$(AscW(Mid$(Text, i, 1)) And 65535)
    Next
    Codes = "[" & Codes & "]"
End Function
