VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Clipboard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "-"
' The system's clipboard (vb6-lang/24-app-and-globals.md "Clipboard"). It may hold a thing in several formats at once: what the program
' puts there stands beside what it put there before, until it clears the clipboard or another program writes to it.
Option Explicit

Public Sub Clear()
    SysClip.ClipOpen
    SysClip.ClipEmpty
    SysClip.ClipClose
End Sub

' The text in vbCFText (which is Unicode text), vbCFRTF or vbCFLink; "" when there is none.
Public Function GetText(Optional ByVal Format As Variant) As String
    GetText = SysClip.ClipText(TextCode(Format))
End Function

Public Sub SetText(ByVal Str As String, Optional ByVal Format As Variant)
    Dim code As Long, i As LongLong
    code = TextCode(Format)
    i = InStr(Str, vbNullChar)
    If i > 0 Then Str = Strings.Left$(Str, i - 1)
    SysClip.ClipSet Str, IIf(code = 1, 13, code)
End Sub

Private Function TextCode(ByVal Given As Variant) As Long
    TextCode = 1
    If Not IsMissing(Given) Then TextCode = FormatCode(CLng(Given))
    If Not IsTextFormat(TextCode) Then FormError 460
End Function

' The picture in a format, or in the first picture format that is there; an empty picture when there is none.
Public Function GetData(Optional ByVal Format As Variant) As StdPicture
    Dim code As Long
    If Not IsMissing(Format) Then code = FormatCode(CLng(Format))
    If code <> 0 And code <> 9 And Not IsPictureFormat(code) Then FormError 460
    If code <> 9 Then Set GetData = SysClip.ClipPicture(code)
    If GetData Is Nothing Then Set GetData = NoPicture()
End Function

' An icon goes as a bitmap.
Public Sub SetData(ByVal Picture As StdPicture, Optional ByVal Format As Variant)
    Dim code As Long, own As Long
    If Picture Is Nothing Then RaiseNumber 91
    If Not IsMissing(Format) Then code = FormatCode(CLng(Format))
    own = Choose(Picture.Type + 2, 0, 0, 8, 3, 8, 14)
    If own = 0 Then Exit Sub
    Select Case code
    Case 0
    Case 2, 8: If own <> 8 Then FormError 461
    Case 3, 14: If own = 8 Then FormError 461
    Case Else: FormError 461
    End Select
    SysClip.ClipSet Picture.Still(), own
End Sub

' Whether there is something in a format: also vbCFFiles, or the number of a registered format.
Public Function GetFormat(ByVal Format As Long) As Boolean
    GetFormat = SysClip.ClipHas(FormatCode(Format))
End Function
