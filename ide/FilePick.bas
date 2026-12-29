Attribute VB_Name = "FilePick"
' Asking for a file: the system's own dialog on Windows, FileBox on Linux.
Option Explicit

#If Linux Then

' Filter: "Text|*.a;*.b|Text|*.c". "": the user does not want to.
Public Function AskFile(ByVal Title As String, ByVal Saving As Boolean, ByVal Filter As String, ByVal InFolder As String, ByVal Name As String) As String
    Dim f As FileBox
    Set f = New FileBox
    AskFile = f.Ask(Title, Saving, Filter, InFolder, Name)
    Unload f
End Function

#Else

Private Type OPENFILENAMEW
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    lpstrFilter As LongPtr
    lpstrCustomFilter As LongPtr
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As LongPtr
    nMaxFile As Long
    lpstrFileTitle As LongPtr
    nMaxFileTitle As Long
    lpstrInitialDir As LongPtr
    lpstrTitle As LongPtr
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As LongPtr
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As LongPtr
    pvReserved As LongPtr
    dwReserved As Long
    FlagsEx As Long
End Type
Private Declare PtrSafe Function GetOpenFileNameW Lib "comdlg32" (ByRef Data As OPENFILENAMEW) As Long
Private Declare PtrSafe Function GetSaveFileNameW Lib "comdlg32" (ByRef Data As OPENFILENAMEW) As Long

' Filter: "Text|*.a;*.b|Text|*.c". "": the user does not want to.
Public Function AskFile(ByVal Title As String, ByVal Saving As Boolean, ByVal Filter As String, ByVal InFolder As String, ByVal Name As String) As String
    Dim o As OPENFILENAMEW, buf As String, filters As String, ext As String, ok As Long, first As String, p As Long
    buf = Name & String$(32768 - Len(Name), 0)
    filters = Replace(Filter, "|", vbNullChar) & vbNullChar & vbNullChar
    first = Split(Filter, "|")(1)
    p = InStr(first & ";", ";")
    ext = Mid$(Left$(first, p - 1), 3)
    If ext = "*" Then ext = ""
    o.lStructSize = LenB(o)
    o.hwndOwner = MainWindow.hWnd
    o.lpstrFilter = StrPtr(filters)
    o.lpstrFile = StrPtr(buf)
    o.nMaxFile = 32768
    o.lpstrInitialDir = StrPtr(InFolder)
    o.lpstrTitle = StrPtr(Title)
    If ext <> "" Then o.lpstrDefExt = StrPtr(ext)
    If Saving Then
        o.Flags = &H80806                ' EXPLORER, PATHMUSTEXIST, OVERWRITEPROMPT, HIDEREADONLY
        ok = GetSaveFileNameW(o)
    Else
        o.Flags = &H81804                ' EXPLORER, PATHMUSTEXIST, FILEMUSTEXIST, HIDEREADONLY
        ok = GetOpenFileNameW(o)
    End If
    If ok <> 0 Then AskFile = Left$(buf, InStr(buf, vbNullChar) - 1)
End Function

#End If
