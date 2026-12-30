Attribute VB_Name = "Work"
' A program whose code is changed while it is stopped (tests/step11/ide/README.md).
Option Explicit

Private mList(1 To 3) As Long
Private mName As String

Public Sub Main()
    Dim i As Long, s As String
    mName = "list"
    For i = 1 To 3
        mList(i) = i * 10
        s = s & Part(i)
        Debug.Print mName; i; s
    Next
    FMain.Show
End Sub

Public Function Part(ByVal N As Long) As String
    Part = "<" & N & ">"
End Function
