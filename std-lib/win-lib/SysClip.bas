Attribute VB_Name = "SysClip"
' The clipboard as Windows has it, for the class Clipboard. Values and formats: Transfers.bas.
Option Explicit

Private Declare Function OpenClipboard Lib "user32" (ByVal hWndNewOwner As LongPtr) As Long
Private Declare Function CloseClipboard Lib "user32" () As Long
Private Declare Function EmptyClipboard Lib "user32" () As Long
Private Declare Function SetClipboardData Lib "user32" (ByVal uFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare Function GetClipboardData Lib "user32" (ByVal uFormat As Long) As LongPtr
Private Declare Function IsClipboardFormatAvailable Lib "user32" (ByVal uFormat As Long) As Long
Private Declare Function EnumClipboardFormats Lib "user32" (ByVal uFormat As Long) As Long
Private Declare Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function GetTickCount64 Lib "kernel32" () As LongLong
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private mWritten As Long                  ' Windows' number for the content after this program wrote it

' Another program may have it open for a moment: that is waited for, up to a second.
Public Sub ClipOpen()
    Dim last As LongLong
    last = GetTickCount64() + 1000
    Do While OpenClipboard(0) = 0
        If GetTickCount64() >= last Then FormError 521
        Sleep 10
    Loop
End Sub

' Empties it, while it is open.
Public Sub ClipEmpty()
    EmptyClipboard
End Sub

' After the program changed it. Closing makes Windows add the forms it has of itself, which counts as another content.
Public Sub ClipClose()
    CloseClipboard
    mWritten = GetClipboardSequenceNumber()
End Sub

' Puts Value (a String or a picture) there; what another program wrote goes away.
Public Sub ClipSet(ByVal Value As Variant, ByVal Code As Long)
    Dim v(0 To 5) As Variant, k As Long, i As Long, number As Long, text As String
    ClipOpen
    On Error GoTo Failed
    If GetClipboardSequenceNumber() <> mWritten Then
        EmptyClipboard
    ElseIf IsClipboardFormatAvailable(Code) <> 0 Then
        ' Windows keeps the forms it made from the old value: everything is written again, in the order it stands in
        For i = 0 To 5
            Do
                k = EnumClipboardFormats(k)
            Loop Until k = 0 Or k = 13 Or k = 8 Or k = 3 Or k = 14 Or (k >= 49152 And IsTextFormat(k))
            If k = 0 Then Exit For
            Select Case k
            Case Code, 17 - Code                      ' (the two kinds of metafile, 3 and 14, stand for one another)
            Case 13: v(i) = Array(k, TextOf(GetClipboardData(k)))
            Case 8: v(i) = Array(k, BitmapThere())
            Case Else: v(i) = Array(k, ValueOf(GetClipboardData(k), k))
            End Select
        Next
        EmptyClipboard
        For i = 0 To 5
            If IsArray(v(i)) Then Give v(i)(1), v(i)(0)
        Next
    End If
    Give Value, Code
Failed:
    number = Err.Number: text = Err.Description
    ClipClose
    If number <> 0 Then Err.Raise number, , text
End Sub

Private Sub Give(ByVal Value As Variant, ByVal Code As Long)
    Dim h As LongLong
    If Code = 8 Then
        ' first of all with its opacity, when it has any: some programs take the first format that they know
        h = HandleOf(Value, PngCode())
        If h <> 0 Then If SetClipboardData(PngCode(), h) = 0 Then GlobalFree h
    End If
    h = HandleOf(Value, Code)
    If h = 0 Then RaiseNumber 7
    If SetClipboardData(Code, h) <> 0 Then Exit Sub
    If Code <> 3 And Code <> 14 Then GlobalFree h             ' (a metafile that Windows did not take goes with the program)
    RaiseNumber 7
End Sub

Public Function ClipHas(ByVal Code As Long) As Boolean
    ClipHas = IsClipboardFormatAvailable(Code) <> 0
    If Not ClipHas And (Code = 2 Or Code = 8) Then ClipHas = IsClipboardFormatAvailable(PngCode()) <> 0
End Function

Public Function ClipText(ByVal Code As Long) As String
    Dim h As LongLong
    ClipOpen
    On Error GoTo Done
    If Code = 1 Then
        h = GetClipboardData(13)
        If h <> 0 Then ClipText = TextOf(h)
    Else
        h = GetClipboardData(Code)
        If h <> 0 Then ClipText = ValueOf(h, Code)
    End If
Done:
    CloseClipboard
    If Err.Number <> 0 Then Err.Raise Err.Number, , Err.Description
End Function

' The bitmap, while the clipboard is open: with its opacity when that is there. Nothing when there is none.
Private Function BitmapThere() As StdPicture
    Dim h As LongLong
    h = GetClipboardData(PngCode())
    If h <> 0 Then
        On Error Resume Next                           ' (a PNG file that is no good: the plain one)
        Set BitmapThere = ValueOf(h, PngCode())
        ErrClear
        On Error GoTo 0
        If Not BitmapThere Is Nothing Then Exit Function
    End If
    h = GetClipboardData(8)                            ' Windows makes CF_BITMAP and CF_DIB from one another
    If h <> 0 Then Set BitmapThere = ValueOf(h, 8)
End Function

' A picture; Code 0 is the first format there is one in. Nothing when there is none.
Public Function ClipPicture(ByVal Code As Long) As StdPicture
    Dim h As LongLong, k As Long
    ClipOpen
    On Error GoTo Done
    k = Code
    If k = 0 Then
        Do
            k = EnumClipboardFormats(k)
        Loop Until k = 0 Or IsPictureFormat(k)
    End If
    If k = 0 Or k = 2 Or k = 8 Then
        Set ClipPicture = BitmapThere()
    Else
        h = GetClipboardData(k)
        If h <> 0 Then Set ClipPicture = ValueOf(h, k)
    End If
Done:
    CloseClipboard
    If Err.Number <> 0 Then Err.Raise Err.Number, , Err.Description
End Function
