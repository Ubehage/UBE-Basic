Attribute VB_Name = "AppUse"
' The App object (vb6-lang/24-app-and-globals.md "App"): every value, the texts and numbers a program can change, the log in a
' file, and with arguments: "second" says App.PrevInstance, "exit n" and "end n" and "fail n" end with App.ExitCode n.
Option Explicit

Private Checks As Long, Wrong As Long
Private Rounds As Long

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Want As Variant)
    Checks = Checks + 1
    If TypeName(Got) <> TypeName(Want) Then
        Wrong = Wrong + 1
        Console.WriteLine "WRONG " & What & ": " & TypeName(Got) & " " & Got & ", not " & TypeName(Want) & " " & Want
    ElseIf Got <> Want Then
        Wrong = Wrong + 1
        Console.WriteLine "WRONG " & What & ": " & Got & ", not " & Want
    End If
End Sub

Private Function ReadAll(ByVal Path As String) As String
    Dim f As Integer
    f = FreeFile
    Open Path For Input As #f
    Do Until EOF(f)
        ReadAll = ReadAll & Input$(1, #f)
    Loop
    Close #f
End Function

Private Sub Titles()
    Dim i As Long, t As String
    For i = 1 To 20000
        App.Title = "title " & (i Mod 7)
        t = App.Title
        If Left$(t, 6) <> "title " Or Len(t) <> 7 Then Wrong = Wrong + 1
        App.OleServerBusyTimeout = i
    Next
    AtomicAdd Rounds, 1
End Sub

Private Sub Values()
    Dim a As App, n As Long
    Check "Title", App.Title, "Title of ""AppUse"" " & ChrW$(937)
    Check "HelpFile", App.HelpFile, "help me.chm"
    Check "Major", App.Major, 2
    Check "Minor", App.Minor, 3
    Check "Revision", App.Revision, 45
    Check "Comments", App.Comments, "My comments"
    Check "CompanyName", App.CompanyName, "My company"
    Check "FileDescription", App.FileDescription, "My description"
    Check "LegalCopyright", App.LegalCopyright, ChrW$(169) & " me"
    Check "LegalTrademarks", App.LegalTrademarks, "My trademarks"
    Check "ProductName", App.ProductName, "My product"
    Check "StartMode", App.StartMode, 0
    Check "vbSModeStandalone", vbSModeStandalone, 0&
    Check "NonModalAllowed", App.NonModalAllowed, True
    Check "RetainedProject", App.RetainedProject, False
    Check "UnattendedApp", App.UnattendedApp, False
    Check "TaskVisible", App.TaskVisible, True
    App.TaskVisible = False
    Check "TaskVisible off", App.TaskVisible, False
    App.TaskVisible = True
    Check "OleServerBusyTimeout", App.OleServerBusyTimeout, 10000&
    Check "OleServerBusyMsgTitle", App.OleServerBusyMsgTitle, App.Title
    Check "OleServerBusyMsgText", App.OleServerBusyMsgText, ""
    Check "OleServerBusyRaiseError", App.OleServerBusyRaiseError, False
    Check "OleRequestPendingTimeout", App.OleRequestPendingTimeout, 5000&
    Check "OleRequestPendingMsgTitle", App.OleRequestPendingMsgTitle, App.Title
    Check "OleRequestPendingMsgText", App.OleRequestPendingMsgText, ""
    App.OleServerBusyTimeout = 0: App.OleRequestPendingTimeout = -1
    App.OleServerBusyRaiseError = True
    App.OleServerBusyMsgTitle = "busy": App.OleServerBusyMsgText = "wait": App.OleRequestPendingMsgText = "pending"
    Check "timeouts", App.OleServerBusyTimeout & " " & App.OleRequestPendingTimeout & " " & App.OleServerBusyRaiseError, "0 -1 True"
    Check "messages", App.OleServerBusyMsgTitle & "|" & App.OleServerBusyMsgText & "|" & App.OleRequestPendingMsgText, "busy|wait|pending"
    App.Title = String$(50, "t")
    Check "long title", Len(App.Title), 50^
    Check "pending title follows", App.OleRequestPendingMsgTitle, App.Title
    App.Title = ""
    Check "empty title", App.Title, ""
    App.HelpFile = "other.chm"
    Check "HelpFile set", App.HelpFile, "other.chm"
    Check "TypeName", TypeName(App), "App"
    Set a = App
    Check "the same object", a Is App, True
    a.Title = "through a"
    Check "Title through a", App.Title, "through a"
    With App
        Check "With", .Title, "through a"
        .Title = "With"
    End With
    Check "after With", App.Title, "With"
    Check "PrevInstance", App.PrevInstance, False
    Check "ThreadID", App.ThreadID <> 0, True
    Check "hInstance", App.hInstance <> 0 And App.hInstance Mod 4096 = 0, True
#If Linux Then
    ' the program's header
    Dim b(0 To 3) As Byte
    Check "ExitCode", App.ExitCode, 0&
#End If
    Check "the path is there", Dir$(App.Path & Mark() & App.EXEName & Ext()) <> "", True
End Sub

Private Function Mark() As String
#If Linux Then
    Mark = "/"
#Else
    Mark = "\"
#End If
End Function

Private Function Ext() As String
#If Not Linux Then
    Ext = ".exe"
#End If
End Function

Private Sub Logs()
    Dim f As String, id As String, head As String, want As String
    f = App.Path & Mark() & "app log" & ChrW$(230) & ".txt"
    If Dir$(f) <> "" Then Kill f
    id = ": Thread ID: " & App.ThreadID & " ,Logged: "
    Check "LogMode at the start", App.LogMode, 1&
    Check "LogPath at the start", App.LogPath, ""
    App.StartLogging f, vbLogToFile
    Check "LogMode", App.LogMode, 2&
    Check "LogPath", App.LogPath, f
    App.LogEvent "first " & ChrW$(937)
    App.LogEvent "a warning", vbLogEventTypeWarning
    App.LogEvent "an error", vbLogEventTypeError
    App.LogEvent "", vbLogEventTypeInformation
    want = "Information Application " & f & id & "first " & ChrW$(937) & vbCrLf & "Warning     Application " & f & id & "a warning" & vbCrLf & _
        "Error       Application " & f & id & "an error" & vbCrLf & "Information Application " & f & id & vbCrLf
    Check "the file", ReadAll(f), want
    App.StartLogging f, vbLogToFile Or vbLogThreadID
    Check "LogMode with thread id", App.LogMode, 34&
    App.LogEvent "more"
    Check "goes on", ReadAll(f), want & "Information Application " & f & id & "more" & vbCrLf
    App.StartLogging f, vbLogToFile Or vbLogOverwrite
    Check "emptied", ReadAll(f), ""
    App.LogEvent "again"
    Check "written again", ReadAll(f), "Information Application " & f & id & "again" & vbCrLf
    On Error Resume Next
    App.StartLogging App.Path & Mark() & "no such folder" & Mark() & "x.txt", vbLogToFile
    Check "no folder", Err.Number, 76&
    Err.Clear
    App.StartLogging f, 4
    Check "a wrong mode", Err.Number, 380&
    Err.Clear
    App.StartLogging f, 64
    Check "a wrong flag", Err.Number, 380&
    Err.Clear
    App.LogEvent "x", 3
    Check "a wrong type", Err.Number, 380&
    Err.Clear
    On Error GoTo 0
    Check "nothing changed", App.LogPath & " " & App.LogMode, f & " 2"
    App.StartLogging "", vbLogOff
    App.LogEvent "not to be seen"
    Check "off", App.LogMode & " [" & App.LogPath & "]", "1 []"
    Kill f
End Sub

Sub Main(): Console.Show
    Dim c() As String, t(1 To 4) As Thread, i As Long
    c = Split(Command$() & "  ", " ")
    Select Case c(0)
    Case "second": Console.WriteLine "PrevInstance " & App.PrevInstance: Exit Sub
    Case "wait"
        Console.WriteLine "PrevInstance " & App.PrevInstance
        Dim s As Single
        s = Timer
        Do While Timer < s + Val(c(1)): DoEvents: Loop
        Exit Sub
    Case "exit": App.ExitCode = Val(c(1)): Exit Sub
    Case "end": App.ExitCode = Val(c(1)): End
    Case "fail": App.ExitCode = Val(c(1)): Error 5
    End Select
    Values
    Logs
    For i = 1 To 4: Set t(i) = CallNew Titles(): Next
    For i = 1 To 4: t(i).Wait: Next
    Check "threads", Rounds, 4&
    Console.WriteLine Checks & " checks, " & Wrong & " wrong"
End Sub
