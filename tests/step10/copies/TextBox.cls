VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TextBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' This project's copy of procedures of the library (TextBox.cls). What is unchanged here stays the library's own.
Option Explicit
Inherits Control
Shows DataSource DataField DataMember DataChanged DataFormat

Public Event Change()
Attribute Change.UBE_CopyOf = "59745c4431e624f7"
Private mText As String           ' until there is a window
Attribute mText.UBE_CopyOf = "33eab40c3c2dad5c"
Private mMax As Long
Attribute mMax.UBE_CopyOf = "748f1bc406a649db"
Private mQuiet As Boolean         ' the text is being set by code
Attribute mQuiet.UBE_CopyOf = "65f5ef033e670e81"

Private Function TextNow() As String
Attribute TextNow.UBE_CopyOf = "60fe988531f1a85d"
    Dim n As LongLong, s As LongLong
    If Handle = 0 Then TextNow = mText: Exit Function
    n = Win32.GetWindowTextLengthW(Handle)
    If n = 0 Then Exit Function
    s = StrAlloc(n * 2)
    n = Win32.GetWindowTextW(Handle, s, n + 1)
    TextNow = Strings.Left$(StrTake(s), n)
End Function

Public Property Get Text() As String
Attribute Text.UBE_CopyOf = "67ad7efc75cfcfca"
Attribute Text.VB_UserMemId = 0
    Ready
    Text = TextNow()
End Property

Public Property Let Text(ByVal NewText As String)
Attribute Text.UBE_CopyOf = "63bdba8c3d91bf92"
    Ready
    NewText = UCase$(NewText)                 ' (changed)
    LookMain.Report "set to " & NewText
    If Handle = 0 Then mText = NewText: Exit Property
    If mMax > 0 Then NewText = Strings.Left$(NewText, mMax)
    If NewText = TextNow() Then Exit Property
    mQuiet = True
    Win32.SetWindowTextW Handle, StrPtr(NewText & "")
    mQuiet = False
    Altered
    RaiseEvent Change
End Property
