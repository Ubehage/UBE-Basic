Attribute VB_Name = "ClipUse"
' What this program wrote stays together also when another reader asked for a form that Windows makes by itself.
Option Explicit
Private Declare Function OpenClipboard Lib "user32" (ByVal h As LongPtr) As Long
Private Declare Function CloseClipboard Lib "user32" () As Long
Private Declare Function GetClipboardData Lib "user32" (ByVal f As Long) As LongPtr
Private Declare Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal h As LongPtr) As LongPtr
Private Declare Function lstrlenA Lib "kernel32" (ByVal p As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal d As LongPtr, ByVal s As LongPtr, ByVal n As LongPtr)

Private Declare Sub Sleep Lib "kernel32" (ByVal n As Long)
Private Declare Function GetDesktopWindow Lib "user32" () As LongPtr

' Another thread holds the clipboard open for a while, as another program could.
Private Sub Hold(ByVal Milliseconds As Long)
    OpenClipboard GetDesktopWindow()
    Sleep Milliseconds
    CloseClipboard
End Sub

Private Function Ansi() As String
    Dim h As LongPtr, p As LongPtr, b() As Byte
    OpenClipboard 0
    h = GetClipboardData(1)
    If h <> 0 Then
        p = GlobalLock(h)
        ReDim b(0 To lstrlenA(p))
        CopyMemory VarPtr(b(0)), p, UBound(b)
        Ansi = Split(StrConv(b, vbUnicode), vbNullChar)(0)
    End If
    GetClipboardData 2
    CloseClipboard
End Function

' An error that was passed over stays in Err; reading and writing do not raise it again.
Private Function WithOldError() As String
    On Error GoTo Bad
    PassOver
    Clipboard.SetText "text"
    PassOver
    WithOldError = Clipboard.GetText
    Clipboard.SetData LoadPicture("rgb24.bmp")
    PassOver
    WithOldError = WithOldError & " " & (Clipboard.GetData.Width > 0)
    Exit Function
Bad: WithOldError = "error " & Err.Number
End Function

Private Sub PassOver()
    On Error Resume Next
    Err.Raise 343
End Sub

Sub Main()
    Dim n As Long, i As Long, s As String
    On Error Resume Next
    ChDrive App.Path: ChDir App.Path
    Open "results.txt" For Output As #1
    Clipboard.Clear
    Clipboard.SetText "one"
    n = GetClipboardSequenceNumber()
    Print #1, "ANSI form: " & Ansi()
    Print #1, "number after reading: " & GetClipboardSequenceNumber() - n
    Clipboard.SetText "{\rtf1 x}", vbCFRTF
    Print #1, "both: " & Clipboard.GetText & " | " & Clipboard.GetText(vbCFRTF) & " | " & Ansi()
    Clipboard.SetText "two"
    Print #1, "new text: " & Clipboard.GetText & " | " & Clipboard.GetText(vbCFRTF) & " | " & Ansi()
    Clipboard.SetData LoadPicture("rgb24.bmp")
    Print #1, "a picture too: " & Clipboard.GetText & " | " & Clipboard.GetData.Width & " " & Clipboard.GetData(2).Width & " " & Ansi()
    Clipboard.SetText Str:="three", Format:=1
    Print #1, "named: " & Clipboard.GetText(Format:=1) & " | " & Clipboard.GetData(Format:=8).Width & " " & Ansi()
    Clipboard.SetText ChrW$(1046) & ChrW$(8364) & ChrW$(9731)
    s = Clipboard.GetText
    For i = 1 To Len(s): Print #1, Hex$(AscW(Mid$(s, i))); " ";: Next
    Print #1, Err.Number
    Dim t As Thread, d As Double
    Clipboard.SetText "held"
    Set t = CallNew Hold(300)
    Sleep 100
    d = Timer: s = "": s = Clipboard.GetText
    Print #1, "held for a moment: " & s & ", error " & Err.Number & ", waited " & (Timer - d > 0.1 And Timer - d < 0.6)
    t.Wait
    Set t = CallNew Hold(3000)
    Sleep 100
    d = Timer: s = "": s = Clipboard.GetText
    Print #1, "held for long: " & s & ", error " & Err.Number & " " & Err.Description & ", waited " & (Timer - d > 0.7 And Timer - d < 2.5)
    Err.Clear
    Clipboard.SetText "x": Print #1, "SetText: " & Err.Number & ", there is text: " & Clipboard.GetFormat(1)
    t.Wait: Err.Clear
    Print #1, "after: " & Clipboard.GetText & " " & Err.Number
    Clipboard.Clear: Clipboard.SetData LoadPicture("shape.wmf"): Clipboard.SetData LoadPicture("shape.emf")
    Print #1, "metafiles: " & Clipboard.GetData(3).Type & " " & Clipboard.GetData(14).Type & " " & Clipboard.GetData(3).Width & " " & Clipboard.GetData(14).Width & " " & Err.Number
    Print #1, "with an old error: " & WithOldError()
    Close #1
End Sub
