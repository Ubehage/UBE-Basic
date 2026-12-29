Attribute VB_Name = "SysWeb"
' The network for AsyncRead and Hyperlink: Windows' own client (wininet), with its cache and the user's settings. lin-lib has a module with the
' same procedures.
Option Explicit

Private Declare Function InternetOpenW Lib "wininet" (ByVal lpszAgent As LongPtr, ByVal dwAccessType As Long, ByVal lpszProxy As LongPtr, _
    ByVal lpszProxyBypass As LongPtr, ByVal dwFlags As Long) As LongPtr
Private Declare Function InternetOpenUrlW Lib "wininet" (ByVal hInternet As LongPtr, ByVal lpszUrl As LongPtr, ByVal lpszHeaders As LongPtr, _
    ByVal dwHeadersLength As Long, ByVal dwFlags As Long, ByVal dwContext As LongPtr) As LongPtr
Private Declare Function InternetReadFile Lib "wininet" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal dwNumberOfBytesToRead As Long, _
    ByVal lpdwNumberOfBytesRead As LongPtr) As Long
Private Declare Function InternetQueryDataAvailable Lib "wininet" (ByVal hFile As LongPtr, ByVal lpdwNumberOfBytesAvailable As LongPtr, _
    ByVal dwFlags As Long, ByVal dwContext As LongPtr) As Long
Private Declare Function InternetCloseHandle Lib "wininet" (ByVal hInternet As LongPtr) As Long
Private Declare Function InternetSetStatusCallbackW Lib "wininet" (ByVal hInternet As LongPtr, ByVal lpfnInternetCallback As LongPtr) As LongPtr
Private Declare Function InternetQueryOptionW Lib "wininet" (ByVal hInternet As LongPtr, ByVal dwOption As Long, ByVal lpBuffer As LongPtr, _
    ByVal lpdwBufferLength As LongPtr) As Long
Private Declare Function HttpQueryInfoW Lib "wininet" (ByVal hRequest As LongPtr, ByVal dwInfoLevel As Long, ByVal lpBuffer As LongPtr, _
    ByVal lpdwBufferLength As LongPtr, ByVal lpdwIndex As LongPtr) As Long
Private Declare Function ShellExecuteW Lib "shell32" (ByVal hwnd As LongPtr, ByVal lpOperation As LongPtr, ByVal lpFile As LongPtr, _
    ByVal lpParameters As LongPtr, ByVal lpDirectory As LongPtr, ByVal nShowCmd As Long) As LongPtr
Private Declare Function GetTempPathW Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr) As Long
Private Declare Function GetTempFileNameW Lib "kernel32" (ByVal lpPathName As LongPtr, ByVal lpPrefixString As LongPtr, ByVal uUnique As Long, _
    ByVal lpTempFileName As LongPtr) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long

' Gets what Job.Target names and tells Job of every step.
Public Sub SysFetch(ByVal Job As Download)
    Dim net As LongLong, h As LongLong, b() As Byte, got As Long, flags As Long, n As Long, old As LongLong, size As String, place As String
    net = InternetOpenW(StrPtr("Mozilla/5.0 (compatible; UBE)"), 0, 0, 0, 0)
    If net = 0 Then FailWith Job, GetLastError(): Exit Sub
    If Not Job.Hold(net) Then InternetCloseHandle net: Exit Sub
    old = InternetSetStatusCallbackW(net, AddressOf StepDone)
    flags = &H200                                                     ' INTERNET_FLAG_NO_UI
    If (Job.Options And vbAsyncReadOfflineOperation) <> 0 Then flags = flags Or &H1000000              ' INTERNET_FLAG_FROM_CACHE
    If (Job.Options And vbAsyncReadForceUpdate) <> 0 Then flags = flags Or &H80000000                  ' INTERNET_FLAG_RELOAD
    If (Job.Options And vbAsyncReadResynchronize) <> 0 Then flags = flags Or &H800                     ' INTERNET_FLAG_RESYNCHRONIZE
    If (Job.Options And vbAsyncReadGetFromCacheIfNetFail) <> 0 Then flags = flags Or &H10000           ' INTERNET_FLAG_CACHE_IF_NET_FAIL
    place = Split(Job.Target & "#", "#")(0)                          ' (what comes after a # is for the program alone)
    h = InternetOpenUrlW(net, StrPtr(place), 0, 0, flags, ObjPtr(Job))
    If h = 0 Then
        FailWith Job, GetLastError()
    Else
        n = Val(Header(h, 19))                                        ' HTTP_QUERY_STATUS_CODE
        If n >= 400 Then
            Job.Fail IIf(n = 404 Or n = 410, &H800C0006, &H800C0007), "The server answered " & n & " " & Header(h, 20)
        Else
            If Header(h, 1) <> "" Then Job.Tell vbAsyncStatusCodeMIMETypeAvailable, Trim$(Split(Header(h, 1) & ";", ";")(0))
            size = Header(h, 5)
            If size <> "" Then Job.Size = Val(size)
            Job.Tell vbAsyncStatusCodeBeginDownloadData, Address(h, Job.Target)
            ReDim b(0 To 65535)
            Do
                ' (only what is there: a slow server's bytes are told as they come)
                If InternetQueryDataAvailable(h, VarPtr(n), 0, 0) = 0 Then FailWith Job, GetLastError(): Exit Do
                If n > 65536 Or n < 1 Then n = 65536
                If InternetReadFile(h, VarPtr(b(0)), n, VarPtr(got)) = 0 Then FailWith Job, GetLastError(): Exit Do
                If got = 0 Then Exit Do
                If Not Job.Took(VarPtr(b(0)), got) Then Exit Do
                Job.Tell vbAsyncStatusCodeDownloadingData, Address(h, Job.Target)
            Loop
            ' (a connection that broke ends as if that were all)
            If size <> "" And Not Job.HasFailed And Not Job.IsStopped Then If Job.Got < Val(size) Then FailWith Job, 12030
            If Not Job.HasFailed Then Job.Tell vbAsyncStatusCodeEndDownloadData, Address(h, Job.Target)
        End If
        InternetCloseHandle h
    End If
    If Job.Hold(0) Then InternetCloseHandle net
End Sub

' Ends the transfer that waits at Grip, from another thread. Called twice; InLock: Download.Hold has to wait. (Its handle is ours to close now.)
Public Sub SysFetchStop(ByVal Grip As LongLong, ByVal InLock As Boolean)
    If Not InLock Then InternetCloseHandle Grip
End Sub

' (InternetStatusCallback; Context is the Download.)
Public Sub StepDone(ByVal Handle As LongPtr, ByVal Context As LongPtr, ByVal What As Long, ByVal Info As LongPtr, ByVal Length As Long)
    Dim job As Download
    If Context = 0 Then Exit Sub
    Select Case What
    Case 10, 20, 30, 110
    Case Else: Exit Sub
    End Select
    MemLongLong(VarPtr(job)) = Context
    Select Case What
    Case 10: job.Tell vbAsyncStatusCodeFindingResource, HostOf(job.Target)
    Case 20: job.Tell vbAsyncStatusCodeConnecting, HostOf(job.Target)
    Case 30: job.Tell vbAsyncStatusCodeSendingRequest, ""
    Case 110: job.Tell vbAsyncStatusCodeRedirecting, ""
    End Select
    MemLongLong(VarPtr(job)) = 0
End Sub

Private Function HostOf(ByVal Url As String) As String
    HostOf = Split(Mid$(Url, InStr(Url, "://") + 3) & "/", "/")(0)
End Function

Private Function Header(ByVal Request As LongLong, ByVal What As Long) As String
    Dim b As String, n As Long
    b = String$(1024, vbNullChar)
    n = 2046
    If HttpQueryInfoW(Request, What, StrPtr(b), VarPtr(n), 0) <> 0 Then Header = Left$(b, n \ 2)
End Function

' Where it came from in the end.
Private Function Address(ByVal Request As LongLong, ByVal Target As String) As String
    Dim b As String, n As Long
    b = String$(2100, vbNullChar)
    n = 2100
    Address = Target
    If InternetQueryOptionW(Request, 34, StrPtr(b), VarPtr(n)) <> 0 Then Address = Left$(b, InStr(b, vbNullChar) - 1)       ' INTERNET_OPTION_URL
End Function

' The numbers of VB6 (urlmon's).
Private Sub FailWith(ByVal Job As Download, ByVal Code As Long)
    Select Case Code
    Case 2, 3: Job.Fail &H800C0006, "The object was not found"
    Case 12002: Job.Fail &H800C000B, "The connection has timed out"
    Case 12005, 12006: Job.Fail &H800C000D, "The protocol is not known"
    Case 12007: Job.Fail &H800C0005, "The server was not found"
    Case 12029: Job.Fail &H800C0004, "No connection could be made"
    Case 12037, 12038, 12044, 12045, 12057, 12157, 12169, 12170, 12175: Job.Fail &H800C0019, "The certificate of the server is not valid (" & Code & ")"
    Case Else: Job.Fail &H800C0008, "The download failed (" & Code & ")"
    End Select
End Sub

' A new empty file in the user's folder for such files, "": there is none to be had.
Public Function SysTempFile() As String
    Dim folder As String, name As String, n As Long
    folder = String$(1024, vbNullChar)
    n = GetTempPathW(1024, StrPtr(folder))
    If n = 0 Or n > 1023 Then Exit Function
    name = String$(1300, vbNullChar)
    If GetTempFileNameW(StrPtr(folder), StrPtr("ube"), 0, StrPtr(name)) <> 0 Then SysTempFile = Left$(name, InStr(name, vbNullChar) - 1)
End Function

' Opens a file or an address with the program that the user has for it.
Public Sub SysOpen(ByVal Target As String)
    If ShellExecuteW(0, StrPtr("open"), StrPtr(Target), 0, 0, 1) <= 32 Then Err.Raise &H80070002, , "'" & Target & "' cannot be opened"
End Sub
