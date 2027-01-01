Attribute VB_Name = "Desktop"
' The functions of VB6's Interaction module that show boxes or act on other programs' windows (vb6-lang/14-interaction-info-errors.md):
' MsgBox, InputBox, AppActivate, SendKeys. DesktopData.bas has what is the same on every system, Boxes.bas the boxes, SysKeys.bas the keys.
Option Explicit

' ---------------------------------------------------------------- MsgBox and InputBox

Public Function MsgBox(Prompt As Variant, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, Optional Title As Variant, _
    Optional HelpFile As Variant, Optional Context As Variant) As VbMsgBoxResult
    Dim text As String, caption As String, file As String, topic As LongLong, over As Boolean
    If ProjectCarried Then over = Runtime.BoxBegins() Else over = Runtime.SessionOver
    text = Prompt
    Buttons = BoxStyle(Buttons)
    If IsMissing(Title) Then caption = AppTitle() Else caption = Title
    HelpArgs HelpFile, Context, file, topic
    If ProjectUnattended <> 0 Then
        LogBox "MsgBox: " & IIf(IsMissing(Title), " ", caption) & ", " & text
        MsgBox = UnattendedAnswer(Buttons And 15)
    Else
        BoxCopy = AddressOf CopyBox
        MsgBox = ShowMessage(text, caption, Buttons, file, topic)
        Runtime.BoxOver over
    End If
End Function

' Ctrl+C in a box. (Its own procedure's address, so that a program without MsgBox carries no clipboard code for its error box.)
Private Function CopyBox(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Text As LongPtr, ByVal L As LongPtr) As LongPtr
    On Error Resume Next
    ClipOpen
    ClipEmpty
    ClipSet StrTake(StrCopy(Text)), 13
    ClipClose
End Function

Public Function InputBox(Prompt As Variant, Optional Title As Variant, Optional Default As Variant, Optional XPos As Variant, _
    Optional YPos As Variant, Optional HelpFile As Variant, Optional Context As Variant) As String
    Dim text As String, caption As String, entry As String, x As LongLong, y As LongLong, file As String, topic As LongLong, over As Boolean
    If ProjectCarried Then over = Runtime.BoxBegins() Else over = Runtime.SessionOver
    text = Prompt
    If IsMissing(Title) Then caption = AppTitle() Else caption = Title
    If Not IsMissing(Default) Then entry = Default
    x = NOWHERE
    y = NOWHERE
    If Not IsMissing(XPos) Then x = CLng(XPos)
    If Not IsMissing(YPos) Then y = CLng(YPos)
    HelpArgs HelpFile, Context, file, topic
    If ProjectUnattended <> 0 Then
        LogBox "InputBox: " & IIf(IsMissing(Title), " ", caption) & ", " & text & ", returned " & entry
        InputBox = entry
        Exit Function
    End If
    If x <> NOWHERE Then x = Pixels(x)
    If y <> NOWHERE Then y = Pixels(y)
    If ShowInput(text, caption, entry, file, topic, x, y) Then InputBox = entry           ' (never vbNullString: that says Cancel)
    Runtime.BoxOver over
End Function

' Twips in pixels, never beyond an Integer, where windows end.
Private Function Pixels(ByVal Twips As LongLong) As Long
    XStart
    Pixels = Twips * ScreenDots \ 1440
    If Pixels > 32000 Then Pixels = 32000
    If Pixels < -32000 Then Pixels = -32000
End Function

' ---------------------------------------------------------------- AppActivate and SendKeys

' Gives the focus to the window with this title (else the first that starts with it, else the first that ends with it), or to a
' window of the process with this number, as Shell gives it. The window manager knows the windows and does it.
Public Sub AppActivate(Title As Variant, Optional Wait As Variant)
    OtherWindows.GoToWindow Title, Wait
End Sub

' Types the keys into the window that has the focus (DesktopData.KeysOf). Nothing is sent when there is a fault in the text.
Public Sub SendKeys(Text As String, Optional Wait As Variant)
Attribute SendKeys.UBE_ArgNames = "String Wait"
    Dim q As KeyList, doWait As Boolean, number As Long
    If Not IsMissing(Wait) Then doWait = Wait
    q.Layout = SysKeyLayout()
    On Error GoTo Failed
    KeysOf Text, q
    SysSendKeys q
    SysKeyDone q.Layout
    If doWait Then SysDoEvents
    Exit Sub
Failed:
    number = Err.Number
    SysKeyDone q.Layout
    RaiseNumber number
End Sub
