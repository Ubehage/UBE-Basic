Attribute VB_Name = "C3"
Option Explicit
Option Console
Private Declare Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
Private Say As New Console
Private Sub Reads()
    Dim s As String
    On Error Resume Next
    Do: s = Clipboard.GetText: Loop
End Sub
' C3 how : ways to end with something on the clipboard; lost: the X server goes meanwhile
Sub Main()
    Dim t As Thread, n As Long, a() As String, i As Long
    a = Split(Command$ & "  ", " ")
    Say.Show
    Clipboard.Clear: Clipboard.SetText "kept by " & a(0)
    Select Case a(0)
    Case "end": End
    Case "error": n = 0: n = 1 \ n
    Case "reader": Set t = CallNew Reads(): usleep 200000: End
    Case "rich": Clipboard.SetText "{\rtf1 r}", vbCFRTF: Clipboard.SetData LoadPicture("rgb24.bmp")
    Case "big": Clipboard.SetText String$(30000000, "b")
    Case "lost"
        On Error Resume Next
        For i = 1 To 40
            Clipboard.SetText "s" & i
            Say.WriteLine i & " error " & Err.Number & " [" & Clipboard.GetText & "]": Err.Clear
            usleep 200000
        Next
        Say.WriteLine "still here"
    End Select
End Sub
