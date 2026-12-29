Attribute VB_Name = "M"
Option Explicit
Option Console
' M.exe cases themed [show|ours|trace] : name|width,height,options|steps  (options: s scroll bars, a all styles, e sunken edge)
Sub Main()
    Dim s As String, a() As String, b() As String
    a = Split(Command$ & "    ", " ")
    MdiStart "out/m.txt", Val(a(1)), a(2) = "trace"
    Open a(0) For Input As #5
    Do Until EOF(5)
        Line Input #5, s
        b = Split(s, "|")
        If UBound(b) >= 2 And Left$(s, 1) <> "#" Then If a(2) = "show" Or a(2) = "ours" Then MdiBench.ShowOne -(a(2) = "ours"), b(0), b(1), b(2) Else MdiBench.Compare b(0), b(1), b(2)
    Loop
    MdiEnd
End Sub
