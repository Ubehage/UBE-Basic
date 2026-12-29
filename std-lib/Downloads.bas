Attribute VB_Name = "Downloads"
' AsyncRead of UserControls (vb6-lang/23-components.md "AsyncRead"). Files are read at once; for everything else a thread of its own asks the network
' (SysWeb.bas), and what it tells comes to the UserControl through a message, so that the events run on the UserControl's thread.
Option Explicit

Public Type DownloadNote
    Code As Long                  ' AsyncStatusCodeConstants
    Text As String
    Got As LongLong
    Size As LongLong
End Type

Public Sub ReadAsync(ByVal U As UserControl, ByVal Target As String, ByVal Kind As Long, ByVal Name As String, ByVal Options As Long)
    Dim d As Download, t As Thread
    If Target = "" Then RaiseNumber 5
    If Kind < vbAsyncTypePicture Or Kind > vbAsyncTypeByteArray Then RaiseNumber 5
    Set d = New Download
    d.Kind = Kind
    d.Name = Name
    d.Target = Target
    d.Options = Options
    DownloadProc = AddressOf DownloadsHere
    U.Reads.Add d
    If IsWeb(Target) Then
        If (Options And vbAsyncReadSynchronousDownload) <> 0 Then
            d.Start 0, U
            FetchNow d
        Else
            d.Start U.Handle, Nothing
            Set t = CallNew FetchNow(d)
            t.LetGo
        End If
    Else
        d.Start 0, U
        On Error GoTo Failed
        ReadFileNow d, PathOf(Target)
    End If
    Exit Sub
Failed:
    Dim number As Long, text As String
    number = Err.Number: text = Err.Description
    Drop U, d
    Err.Raise number, , text
End Sub

' The thread of a transfer. (What goes wrong is told by AsyncProperty.Value.)
Public Sub FetchNow(ByVal Job As Download)
    On Error GoTo Failed
    SysFetch Job
    Job.Finish
    Exit Sub
Failed:
    Job.Fail Err.Number, Err.Description
    Job.Finish
End Sub

' Whether Target begins with the name of a protocol other than file. (One letter is a drive.)
Private Function IsWeb(ByVal Target As String) As Boolean
    Dim i As Long, k As Long
    i = InStr(Target, "://")
    If i < 3 Then Exit Function
    For k = 1 To i - 1
        If Not Mid$(Target, k, 1) Like "[A-Za-z0-9+.-]" Then Exit Function
    Next
    IsWeb = (LCase$(Left$(Target, i - 1)) <> "file")
End Function

' The path that Target, a path or a file URL, means.
Private Function PathOf(ByVal Target As String) As String
    Dim mark As String
    PathOf = Target
    If LCase$(Left$(Target, 7)) = "file://" Then
        mark = SysPathMark()
        Target = Unescaped(Mid$(Target, 8))
        If LCase$(Left$(Target, 10)) = "localhost/" Then Target = Mid$(Target, 10)
        If mark = "\" Then
            Target = Replace(Target, "/", "\")
            If Target Like "\[A-Za-z][:|]*" Then
                Target = Mid$(Target, 2, 1) & ":" & Mid$(Target, 4)
            ElseIf Left$(Target, 1) <> "\" And Not Target Like "?:*" Then
                Target = "\\" & Target
            End If
        End If
        PathOf = Target
    End If
End Function

' %41 becomes A; the bytes are UTF-8.
Public Function Unescaped(ByVal Text As String) As String
    Dim b() As Byte, n As LongLong, p As LongLong, i As LongLong, k As LongLong, h As String
    p = Utf8Of(Text, n)
    i = 0
    Do While i < n
        If MemByte(p + i) = 37 And i + 2 < n Then
            h = Chr$(MemByte(p + i + 1)) & Chr$(MemByte(p + i + 2))
            If h Like "[0-9A-Fa-f][0-9A-Fa-f]" Then MemByte(p + i + 2) = CLng("&H" & h): i = i + 2
        End If
        MemByte(p + k) = MemByte(p + i)
        k = k + 1
        i = i + 1
    Loop
    MemByte(p + k) = 0
    Unescaped = Utf16At(p)
    MemFree p
End Function

Private Function Utf16At(ByVal P As LongLong) As String
    Dim n As LongLong, i As LongLong, c As Long, more As Long
    Do While MemByte(P + n) <> 0: n = n + 1: Loop
    Do While i < n
        c = MemByte(P + i)
        i = i + 1
        more = 0
        If c >= 240 Then more = 3: c = c And 7 Else If c >= 224 Then more = 2: c = c And 15 Else If c >= 192 Then more = 1: c = c And 31
        Do While more > 0 And i < n
            c = c * 64 + (MemByte(P + i) And 63)
            i = i + 1
            more = more - 1
        Loop
        If c >= 65536 Then
            Utf16At = Utf16At & ChrW$(&HD800& + (c - 65536) \ 1024) & ChrW$(&HDC00& + (c And 1023))
        Else
            Utf16At = Utf16At & ChrW$(c)
        End If
    Loop
End Function

' VB6 reads a file inside AsyncRead, with these steps.
Private Sub ReadFileNow(ByVal Job As Download, ByVal Path As String)
    Dim b() As Byte, n As LongLong, handle As LongLong, device As Boolean, got As LongLong, rc As Long, at As LongLong, first As Boolean
    Dim a As Long, size As LongLong, f(0 To 7) As LongLong, name As String
    name = SysFullPath(Path)
    If name = "" Then name = Path
    Job.Tell vbAsyncStatusCodeSendingRequest, ""
    If Job.IsStopped Then Exit Sub
    If SysPathInfo(name, a, size, VarPtr(f(0))) <> 0 Then RaiseNumber 53
    If (a And vbDirectory) <> 0 Then RaiseNumber 75
    If SysFileOpen(name, 1, 0, False, handle, device) <> 0 Then RaiseNumber 75
    ReDim b(0 To 262143)
    first = True
    Do
        rc = SysFileRead(handle, at, VarPtr(b(0)), 262144, got)
        If rc <> 0 Then SysFileClose handle: RaiseNumber 57
        If first Then
            first = False
            Job.Tell vbAsyncStatusCodeMIMETypeAvailable, MimeOf(name, VarPtr(b(0)), got)
            Job.Size = size
            Job.Tell vbAsyncStatusCodeCacheFileNameAvailable, name
        End If
        If got = 0 Then Exit Do
        If Not Job.Took(VarPtr(b(0)), got) Then Exit Do
        at = at + got
    Loop
    SysFileClose handle
    If Job.IsStopped Then Exit Sub
    If Not Job.HasFailed Then Job.Tell vbAsyncStatusCodeEndDownloadData, "file://" & name
    Job.Finish
End Sub

' What the first N bytes at P, or the name, say that it is.
Public Function MimeOf(ByVal Path As String, ByVal P As LongLong, ByVal N As LongLong) As String
    Dim i As LongLong, c As Long
    MimeOf = "application/octet-stream"
    If N = 0 Then MimeOf = "text/plain": Exit Function
    If N >= 4 Then
        Select Case MemLong(P)
        Case &H38464947: MimeOf = "image/gif": Exit Function
        Case &H474E5089: MimeOf = "image/png": Exit Function
        Case &H9AC6CDD7: MimeOf = "image/x-wmf": Exit Function
        Case &H46445025: MimeOf = "application/pdf": Exit Function
        Case &H4034B50: MimeOf = "application/x-zip-compressed": Exit Function
        End Select
        If (MemLong(P) And &HFFFFFF) = &HFFD8FF Then MimeOf = "image/jpeg": Exit Function
        If (MemLong(P) And 65535) = 19778 And N > 14 Then If MemLong(P + 6) = 0 Then MimeOf = "image/bmp": Exit Function
    End If
    For i = 0 To IIf(N > 256, 256, N) - 1
        c = MemByte(P + i)
        If c < 32 Then If c <> 9 And c <> 10 And c <> 12 And c <> 13 And c <> 27 Then Exit Function
    Next
    MimeOf = "text/plain"
    Select Case LCase$(Mid$(Path, InStrRev(Path, ".") + 1))
    Case "htm", "html": MimeOf = "text/html"
    Case "xml": MimeOf = "text/xml"
    Case "css": MimeOf = "text/css"
    End Select
End Function

' ---------------------------------------------------------------- on the UserControl's thread

' Msg 0: the UserControl at Address goes away; else some of its transfers have something to tell.
Public Function DownloadsHere(ByVal Address As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim f As Form, u As UserControl, all As Collection, d As Download, k As Long, list() As Download
    Set f = FormObject(Address)
    Set u = f
    Set all = u.Reads
    If all.Count = 0 Then Exit Function
    ' (a handler may start and end transfers)
    ReDim list(1 To all.Count)
    For k = 1 To all.Count
        Set list(k) = all(k)
    Next
    For k = 1 To UBound(list)
        If Msg = 0 Then
            list(k).Halt
            Drop u, list(k)
        Else
            TellNotes u, list(k)
        End If
    Next
End Function

Public Sub TellNotes(ByVal U As UserControl, ByVal Job As Download)
    Dim n As DownloadNote, p As AsyncProperty
    Do While Job.NextNote(n)
        Set p = New AsyncProperty
        p.Start Job, n, False
        U.RaiseProgress p
    Loop
    If Not Job.IsOver(n) Then Exit Sub
    Drop U, Job
    Set p = New AsyncProperty
    p.Start Job, n, True
    U.RaiseComplete p
End Sub

Private Sub Drop(ByVal U As UserControl, ByVal Job As Download)
    Dim k As Long
    For k = 1 To U.Reads.Count
        If U.Reads(k) Is Job Then U.Reads.Remove k: Exit Sub
    Next
End Sub

' CancelAsyncRead: every transfer of that name.
Public Sub CancelRead(ByVal U As UserControl, ByVal Name As String)
    Dim k As Long, d As Download, found As Boolean
    For k = U.Reads.Count To 1 Step -1
        Set d = U.Reads(k)
        If StrComp(d.Name, Name, vbTextCompare) = 0 Then
            U.Reads.Remove k
            d.Halt
            found = True
        End If
    Next
    If Not found Then Err.Raise &H8007000E, , "System Error &H80070057 (-2147024809). There is no such transfer"
End Sub
