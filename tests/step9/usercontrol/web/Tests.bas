Attribute VB_Name = "Tests"
' AsyncRead from the network (README.md). The program starts its server itself.
Option Explicit

Private mFile As Integer

Public Sub Say(ByVal Text As String)
    Console.WriteLine Text
    Print #mFile, Text
End Sub

Private Sub WaitAll(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Form1.G.Waiting > 0 And Timer - t < Seconds
        DoEvents
    Loop
    If Form1.G.Waiting > 0 Then Say "FAIL: " & Form1.G.Waiting & " did not end": Form1.G.Waiting = 0
End Sub

Private Sub Pause(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds
        DoEvents
    Loop
End Sub

Private Sub One(ByVal Address As String, Optional ByVal Kind As Long = vbAsyncTypeByteArray, Optional ByVal Options As Long)
    Form1.G.Fetch Address, Kind, Options
    If (Options And vbAsyncReadSynchronousDownload) <> 0 Then Say "  returned, waiting for " & Form1.G.Waiting
    WaitAll 30
End Sub

Sub Main()
    Dim b As String, i As Long, t As Double
    Console.Show
    mFile = FreeFile
    Open App.Path & "/results.txt" For Output As #mFile
    b = Command$
    If b = "" Then
        b = "http://127.0.0.1:8123"
        #If Win64 And Not Linux Then
        Shell "powershell -ExecutionPolicy Bypass -File """ & App.Path & "\server.ps1"" 8123", vbHide
        #Else
        Shell "python3 """ & App.Path & "/server.py"" 8123", vbHide
        #End If
        Pause 5
    End If
    Form1.Show
    One b & "/hello"
    One b & "/hello", vbAsyncTypeFile
    One b & "/empty"
    One b & "/chunked"
    One b & "/big"
    One b & "/big", vbAsyncTypeFile
    One b & "/a/moved"
    One b & "/open"
    One b & "/cut"
    One b & "/missing"
    One b & "/hello", vbAsyncTypePicture
    One b & "/echo a" & ChrW$(230) & "%41?x=1#part"
    One b & "/hello", vbAsyncTypeByteArray, vbAsyncReadSynchronousDownload
    One "http://127.0.0.1:8199/hello"
    One "http://no.such.host.invalid/hello"
    One "gopher://127.0.0.1/hello"
    Say "several at once"
    t = Timer
    For i = 1 To 8
        Form1.G.Fetch b & "/echo" & i, vbAsyncTypeByteArray
    Next
    Say "  all started within a second: " & (Timer - t < 1)
    WaitAll 30
    Say "cancel"
    Form1.G.Fetch b & "/slow", vbAsyncTypeByteArray
    Pause 1
    Form1.G.Cancel b & "/slow"
    Say "  steps " & Form1.G.Steps
    Pause 1
    Say "unload while two are on their way"
    Form1.G.Fetch b & "/slow", vbAsyncTypeFile
    Form1.G.Fetch b & "/slow", vbAsyncTypeByteArray
    Pause 0.5
    Unload Form1
    Pause 1
    Form1.Show
    One b & "/quit"
    Form1.G.Fetch "http://10.255.255.1/", vbAsyncTypeByteArray
    Pause 0.2
    Unload Form1
    Say "end"
    Close #mFile
End Sub
