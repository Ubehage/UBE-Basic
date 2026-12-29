Attribute VB_Name = "C1"
Option Explicit
Option Console
Private Declare Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
' C1 what arg ms : small jobs with the clipboard; it stays for ms milliseconds then
Private Function Flags() As String
    Dim i As Long
    For i = 1 To 17: Flags = Flags & Abs(Clipboard.GetFormat(i)): Next
    Flags = Flags & " rtf" & Abs(Clipboard.GetFormat(vbCFRTF)) & " link" & Abs(Clipboard.GetFormat(vbCFLink)) & " 4711:" & Abs(Clipboard.GetFormat(4711))
End Function
Private Function Shown(ByVal s As String) As String
    Shown = "[" & Replace(Replace(s, vbCr, "<CR>"), vbLf, "<LF>") & "]"
End Function
Private Sub Say(ByVal s As String)
    Console.WriteLine s
End Sub
Sub Main()
    Dim a() As String, p As StdPicture, s As String, t As Double
    a = Split(Command$ & "  ", " ")
    Console.Show
    On Error Resume Next
    t = Timer
    Select Case a(0)
    Case "set": Clipboard.Clear: Clipboard.SetText Replace(a(1), "_", vbCrLf)
    Case "get": s = Clipboard.GetText: Say Shown(s)
    Case "rtf": s = Clipboard.GetText(vbCFRTF): Say Shown(s)
    Case "own"
        Clipboard.Clear
        Say "empty " & Flags()
        Clipboard.SetText "one"
        Clipboard.SetText "{\rtf1 x}", vbCFRTF
        Clipboard.SetText "a|b", vbCFLink
        Say Clipboard.GetText & " | " & Clipboard.GetText(vbCFRTF) & " | " & Clipboard.GetText(vbCFLink)
        Clipboard.SetText "two" & vbLf & "x"
        Say Shown(Clipboard.GetText) & " | " & Clipboard.GetText(vbCFRTF)
        Say Flags()
    Case "formats": Say Flags()
    Case "setpic": Clipboard.Clear: Clipboard.SetData LoadPicture(a(1))
    Case "getpic": Set p = Clipboard.GetData: Say p.Type & " " & p.Width & " " & p.Height: If p.Type > 0 Then SavePicture p, a(1)
    Case "big": Clipboard.Clear: Clipboard.SetText String$(CLng(a(1)), "x") & "end"
    Case "len": s = Clipboard.GetText: Say Len(s) & " " & Right$(s, 4)
    End Select
    If Err.Number <> 0 Then Say "error " & Err.Number & " " & Err.Description
    Say a(0) & " done after " & Format$(Timer - t, "0.00") & " s"
    If a(2) <> "" Then usleep CLng(a(2)) * 1000
End Sub
